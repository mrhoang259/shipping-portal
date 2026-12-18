import type { LoadPlanRow } from './loadPlanExcel';

export const SHIPPING_SUMMARY_LINKED_STORAGE_KEY = 'wsv_shipping_summary_linked_v1';

export interface ShippingSummaryLinkedRecord {
  compositeKey: string;
  factoryPoNumber: string;
  quantityPrs: number;
  invoiceNumber: string | null;
  invoiceDate: string | null;
  swedMonth: string | null;
  shipmentStatus: string | null;
  ppNumber: string | null;
  vendorBookingNo: string | null;
  forwarderBookingNo: string | null;
  vesselFlightNo: string | null;
  containerNo: string | null;
  syncedAt: string;
}

export interface SyncInvoiceResult {
  matchedCount: number;
  unmatchedLoadPlanCount: number;
  updatedInvoicesCount: number;
  records: ShippingSummaryLinkedRecord[];
}

export function buildCompositePoQtyKey(factoryPo: string | null | undefined, qty: number | null | undefined): string {
  const poNorm = String(factoryPo ?? '').trim().toUpperCase();
  const qtyNorm = Number.isFinite(Number(qty)) ? Math.round(Number(qty) * 1000) / 1000 : 0;
  return `${poNorm}::${qtyNorm}`;
}

/**
 * Liên kết số Invoice (cùng các thông tin lô liên quan) từ Load Plan sang Shipping Summary
 * theo khóa kép: Factory PO Number + Quantity (prs).
 */
export function syncInvoicesToShippingSummary(
  loadPlanRows: LoadPlanRow[],
  existingSummaryRows?: Array<{
    factoryPoNumber?: string | null;
    factory_po_number?: string | null;
    quantityPrs?: number | null;
    quantity_prs?: number | null;
    invoiceNumber?: string | null;
    invoice_number?: string | null;
  }>
): SyncInvoiceResult {
  const nowIso = new Date().toISOString();
  const lpByKey = new Map<string, LoadPlanRow[]>();

  for (const row of loadPlanRows) {
    if (!row.factory_po_number) continue;
    const key = buildCompositePoQtyKey(row.factory_po_number, row.quantity_prs);
    if (!lpByKey.has(key)) lpByKey.set(key, []);
    lpByKey.get(key)!.push(row);
  }

  const records: ShippingSummaryLinkedRecord[] = [];
  let matchedCount = 0;
  let updatedInvoicesCount = 0;

  if (existingSummaryRows && existingSummaryRows.length > 0) {
    const usedIndexByKey = new Map<string, number>();

    for (const sRow of existingSummaryRows) {
      const fpo = String(sRow.factoryPoNumber ?? sRow.factory_po_number ?? '').trim();
      const qty = Number(sRow.quantityPrs ?? sRow.quantity_prs ?? 0);
      const prevInv = String(sRow.invoiceNumber ?? sRow.invoice_number ?? '').trim() || null;
      const key = buildCompositePoQtyKey(fpo, qty);
      const candidates = lpByKey.get(key) || [];
      const idx = usedIndexByKey.get(key) ?? 0;
      const lpMatch = candidates[idx];

      if (lpMatch) {
        usedIndexByKey.set(key, idx + 1);
        matchedCount += 1;
        if (lpMatch.invoice_number && lpMatch.invoice_number !== prevInv) {
          updatedInvoicesCount += 1;
        }
        records.push({
          compositeKey: key,
          factoryPoNumber: fpo,
          quantityPrs: qty,
          invoiceNumber: lpMatch.invoice_number ?? prevInv,
          invoiceDate: lpMatch.invoice_date ?? null,
          swedMonth: lpMatch.swed_month ?? null,
          shipmentStatus: lpMatch.shipment_status ?? null,
          ppNumber: lpMatch.pp_number ?? null,
          vendorBookingNo: lpMatch.vendor_booking_no ?? null,
          forwarderBookingNo: lpMatch.forwarder_booking_no ?? null,
          vesselFlightNo: lpMatch.vessel_flight_no ?? null,
          containerNo: lpMatch.container_no ?? null,
          syncedAt: nowIso,
        });
      } else {
        records.push({
          compositeKey: key,
          factoryPoNumber: fpo,
          quantityPrs: qty,
          invoiceNumber: prevInv,
          invoiceDate: null,
          swedMonth: null,
          shipmentStatus: null,
          ppNumber: null,
          vendorBookingNo: null,
          forwarderBookingNo: null,
          vesselFlightNo: null,
          containerNo: null,
          syncedAt: nowIso,
        });
      }
    }
  } else {
    for (const [key, group] of lpByKey.entries()) {
      for (const lpMatch of group) {
        matchedCount += 1;
        if (lpMatch.invoice_number) updatedInvoicesCount += 1;
        records.push({
          compositeKey: key,
          factoryPoNumber: lpMatch.factory_po_number,
          quantityPrs: lpMatch.quantity_prs,
          invoiceNumber: lpMatch.invoice_number ?? null,
          invoiceDate: lpMatch.invoice_date ?? null,
          swedMonth: lpMatch.swed_month ?? null,
          shipmentStatus: lpMatch.shipment_status ?? null,
          ppNumber: lpMatch.pp_number ?? null,
          vendorBookingNo: lpMatch.vendor_booking_no ?? null,
          forwarderBookingNo: lpMatch.forwarder_booking_no ?? null,
          vesselFlightNo: lpMatch.vessel_flight_no ?? null,
          containerNo: lpMatch.container_no ?? null,
          syncedAt: nowIso,
        });
      }
    }
  }

  const matchedKeys = new Set(records.filter((r) => r.invoiceNumber).map((r) => r.compositeKey));
  let unmatchedLoadPlanCount = 0;
  for (const r of loadPlanRows) {
    const key = buildCompositePoQtyKey(r.factory_po_number, r.quantity_prs);
    if (!matchedKeys.has(key)) unmatchedLoadPlanCount += 1;
  }

  try {
    if (typeof window !== 'undefined') {
      window.localStorage.setItem(SHIPPING_SUMMARY_LINKED_STORAGE_KEY, JSON.stringify(records));
    }
  } catch {
    // ignore storage quota errors
  }

  return {
    matchedCount,
    unmatchedLoadPlanCount,
    updatedInvoicesCount,
    records,
  };
}

export function loadLinkedShippingSummary(): ShippingSummaryLinkedRecord[] {
  try {
    if (typeof window === 'undefined') return [];
    const raw = window.localStorage.getItem(SHIPPING_SUMMARY_LINKED_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}