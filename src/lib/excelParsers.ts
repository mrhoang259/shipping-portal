import * as XLSX from 'xlsx';
import { ShippingRecord, SIZE_COLUMNS, calcTotalFob, calcNexusInvoice } from './supabase';

export interface DiffChange {
  label: string;
  oldVal: string;
  newVal: string;
}

export interface DiffItem {
  factory_po_number: string;
  status: 'new' | 'changed' | 'same' | 'removed' | 'moved_shipped' | 'moved_cancelled';
  note?: string;
  alreadyInShipped?: boolean;
  incoming: Partial<ShippingRecord>;
  changes: DiffChange[];
}

export interface PackingListCheckResult {
  fileName: string;
  factory_po_number: string;
  ctns: number | null;
  nw_kgs: number | null;
  gw_kgs: number | null;
  cbm: number | null;
  quantity_prs: number | null;
  sizes: Record<string, number>;
}

const normKey = (val: unknown): string =>
  String(val ?? '')
    .trim()
    .toLowerCase()
    .replace(/['’`]/g, '') // bỏ dấu nháy đơn để "WSV'S PO" == "wsvs po"
    .replace(/\s+/g, ' ');

// CHỈ chứa alias của Factory PO (KHÔNG chứa 'po no', 'po number', 'po#' để tránh nhầm với Customer PO)
const FACTORY_PO_ALIASES = [
  'factory po number',
  'factory po#',
  'factory po',
  'factory p/o',
  'f.po#',
  'f.po',
  'fpo',
  'wsvs po#',
  'wsvs po',
  'wsv po#',
  'wsv po',
];

const toNum = (val: unknown): number | null => {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;
  const cleaned = String(val).replace(/,/g, '').replace(/[^\d.\-]/g, '').trim();
  if (!cleaned || cleaned === '-') return null;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
};

/**
 * Chuyển đổi ngày an toàn tuyệt đối (không lệch múi giờ, không lệch DST tháng 3-10):
 * - Ưu tiên số serial gốc của Excel qua XLSX.SSF.parse_date_code
 * - Các chữ như "TBA", "TBD", "N/A" trả về null để không lỗi Supabase
 */
const toDateStr = (val: unknown): string | null => {
  if (val === null || val === undefined || val === '') return null;

  if (typeof val === 'number' && Number.isFinite(val)) {
    const parsed = XLSX.SSF.parse_date_code(Math.floor(val));
    if (parsed && parsed.y && parsed.m && parsed.d) {
      const y = String(parsed.y);
      const m = String(parsed.m).padStart(2, '0');
      const d = String(parsed.d).padStart(2, '0');
      return `${y}-${m}-${d}`;
    }
    return null;
  }

  if (val instanceof Date && !isNaN(val.getTime())) {
    const d = new Date(val.getTime() + 12 * 60 * 60 * 1000);
    const y = d.getUTCFullYear();
    const m = String(d.getUTCMonth() + 1).padStart(2, '0');
    const day = String(d.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  const str = String(val).trim();
  if (!str) return null;
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;

  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, '0');
    const day = String(parsed.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  return null;
};

/**
 * Định dạng SWED Month: lấy tháng/năm từ Ship Window End Date -> mm.yyyy (dạng text)
 * Ví dụ: "2026-11-26" -> "11.2026"
 */
export function formatSwedMonth(dateStr: string | null | undefined): string | null {
  if (!dateStr || !/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) return null;
  const [y, m] = dateStr.split('-');
  return `${m}.${y}`;
}

/**
 * Định dạng hiển thị ngày tháng: dd-mmm-yyyy
 * Ví dụ: "2026-11-26" -> "26-Nov-2026"
 */
export function formatDateDisplay(dateStr: string | null | undefined): string {
  if (!dateStr || !/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) return dateStr ?? '';
  const [y, m, d] = dateStr.split('-');
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const idx = Number(m) - 1;
  if (idx < 0 || idx > 11) return dateStr;
  return `${d}-${months[idx]}-${y}`;
}

export function subtractWorkingDays(dateStr: string | null | undefined, days: number): string | null {
  if (!dateStr || !/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) return null;
  const [y, m, d] = dateStr.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  let remaining = days;
  while (remaining > 0) {
    dt.setUTCDate(dt.getUTCDate() - 1);
    const dow = dt.getUTCDay();
    if (dow !== 0 && dow !== 6) remaining--;
  }
  const yy = dt.getUTCFullYear();
  const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(dt.getUTCDate()).padStart(2, '0');
  return `${yy}-${mm}-${dd}`;
}

/**
 * Đọc file Total Balance (ưu tiên sheet CMH3-Tango), dùng cellDates: false
 * để lấy số serial gốc của Excel -> không bao giờ bị trừ 1 ngày.
 */
export async function parseTotalBalance(file: File): Promise<Partial<ShippingRecord>[]> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
  const targetSheetName =
    wb.SheetNames.find((n) => n.trim().toLowerCase() === 'cmh3-tango') ||
    wb.SheetNames.find((n) => n.toLowerCase().includes('cmh3')) ||
    wb.SheetNames[0];

  const ws = wb.Sheets[targetSheetName];
  const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  if (rows.length === 0) return [];

  let headerRowIdx = -1;
  for (let r = 0; r < Math.min(rows.length, 30); r++) {
    const row = rows[r] || [];
    const normalizedCells = row.map((v) => normKey(v));
    const joined = normalizedCells.join(' | ');
    const hasFactoryPo = normalizedCells.some((cell) =>
      FACTORY_PO_ALIASES.some((alias) => cell === alias || cell.includes(alias))
    );
    const hasCustomerPo = joined.includes('customer po') || joined.includes('customer p/o');
    const hasOtherCol =
      joined.includes('qty') ||
      joined.includes('quantity') ||
      joined.includes('total') ||
      joined.includes('model') ||
      joined.includes('color') ||
      joined.includes('crd') ||
      joined.includes('swed') ||
      joined.includes('ship window') ||
      joined.includes('exgo');

    if ((hasFactoryPo || hasCustomerPo) && hasOtherCol) {
      headerRowIdx = r;
      break;
    }
  }
  if (headerRowIdx === -1) {
    throw new Error("Không tìm thấy dòng tiêu đề (Factory PO / WSV'S PO) trong sheet " + targetSheetName);
  }

  const headerRow = rows[headerRowIdx] || [];
  const normHeaders = headerRow.map((h) => normKey(h));

  const colIndex = (candidates: string[]): number => {
    for (const cand of candidates) {
      const idx = normHeaders.findIndex((h) => h === cand);
      if (idx !== -1) return idx;
    }
    for (const cand of candidates) {
      const idx = normHeaders.findIndex((h) => h !== '' && h.includes(cand));
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const cBuyer = colIndex(['buyer name', 'buyer']);
  const cSeason = colIndex(['season']);
  const cUnitPrice = colIndex(['unit price (usd)', 'unit price', 'fob price', 'price']);
  const cOrderType = colIndex(['order type']);
  const cPoCat = colIndex(['po category']);
  const cHts = colIndex(['hts code', 'hts']);
  const cFactoryPo = colIndex(FACTORY_PO_ALIASES);
  const cCustomerPo = colIndex(['customer po no.', 'customer po number', 'customer po', 'customer p/o']);
  const cBuyerItem = colIndex(['buyer item number', 'buyer item']);
  const cColor = colIndex(['color description', 'color way', 'color']);
  const cDest = colIndex(['destination country', 'destination', 'country']);
  const cWh = colIndex(['warehouse code', 'warehouse']);
  const cShipMethod = colIndex([
    'mos',
    'shipment method',
    'shipping method',
    'ship method',
    'ship mode',
    'shipping mode',
    'ship via',
    'freight mode',
    'delivery mode',
    'transport mode',
  ]);
  const cStyle = colIndex(['style description', 'style name', 'model', 'style']);
  const cGender = colIndex(['gender']);
  const cQty = colIndex([
    'total',
    'quantity (prs)',
    'total quantity',
    'total qty',
    'order qty',
    'po qty',
    'ttl qty',
    'quantity',
    'qty',
    'pairs',
    'prs',
  ]);
  const cCrd = colIndex([
    'requested date (exgo date -rtd)',
    'requested date',
    'exgo date',
    'cargo ready date',
    'revised crd',
    'crd',
    'ex-fty',
    'ex fty',
    'ex-factory',
    'ex factory',
    'xfd',
    'ready date',
  ]);
  const cSwed = colIndex([
    'ship window end date (wsv cfmed)',
    'ship window end date',
    'swed',
    'ship window',
  ]);
  const cVendor = colIndex(['vendor name', 'vendor']);
  const cFinalDest = colIndex(['final destination_nxs', 'final destination']);
  const cOrderReceiveDate = colIndex(['create date', 'created date', 'order receive date', 'order received date']);
  const cRemark = colIndex(['remark', 'notes']);

  const sizeLookup = new Map<string, string>();
  for (const sz of SIZE_COLUMNS) {
    sizeLookup.set(normKey(sz), sz);
    sizeLookup.set(normKey(sz).replace(/\s+/g, ''), sz);
  }
  // Uu tien dong header size UK (so thuan: 3, 3.5, 4, ..., 13.5) nam cung hoac ngay duoi headerRowIdx
  let sizeHeaderRowIdx = headerRowIdx;
  let bestNumericCount = 0;
  for (let r = headerRowIdx; r <= Math.min(rows.length - 1, headerRowIdx + 3); r++) {
    const candidateRow = rows[r] || [];
    let numCount = 0;
    for (let c = 0; c < candidateRow.length; c++) {
      const k = normKey(candidateRow[c]).replace(/\s+/g, '');
      if (/^\d+(\.\d+)?$/.test(k) && (sizeLookup.has(k) || sizeLookup.has(normKey(candidateRow[c])))) {
        numCount++;
      }
    }
    if (numCount > bestNumericCount) {
      bestNumericCount = numCount;
      sizeHeaderRowIdx = r;
    }
  }
  const sizeHeaderRow = rows[sizeHeaderRowIdx] || headerRow;

  const sizeCols: Array<{ col: number; sizeKey: string }> = [];
  for (let c = 0; c < sizeHeaderRow.length; c++) {
    const k = normKey(sizeHeaderRow[c]);
    const matched = sizeLookup.get(k) || sizeLookup.get(k.replace(/\s+/g, ''));
    if (matched) sizeCols.push({ col: c, sizeKey: matched });
  }

  const results: Partial<ShippingRecord>[] = [];
  for (let r = sizeHeaderRowIdx + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const fpo = cFactoryPo !== -1 ? String(row[cFactoryPo] ?? '').trim() : '';
    if (!fpo) continue;

    const sizes: Record<string, number> = {};
    let sizeSum = 0;
    for (const { col, sizeKey } of sizeCols) {
      const n = toNum(row[col]);
      if (n !== null && n !== 0) {
        sizes[sizeKey] = n;
        sizeSum += n;
      }
    }

    const swedDate = cSwed !== -1 ? toDateStr(row[cSwed]) : undefined;
    const rawQty = cQty !== -1 ? toNum(row[cQty]) : null;
    const finalQty = rawQty !== null ? rawQty : sizeSum > 0 ? sizeSum : undefined;

    const rec: Partial<ShippingRecord> = {
      factory_po_number: fpo,
    };

    if (cCustomerPo !== -1) rec.po_number = String(row[cCustomerPo] ?? '').trim() || null;
    if (cBuyerItem !== -1) rec.buyer_item_number = String(row[cBuyerItem] ?? '').trim() || null;
    if (cColor !== -1) rec.color_description = String(row[cColor] ?? '').trim() || null;
    if (cDest !== -1) rec.destination_country = String(row[cDest] ?? '').trim() || null;
    if (cWh !== -1) rec.warehouse_code = String(row[cWh] ?? '').trim() || null;
    if (cShipMethod !== -1) {
      const val = String(row[cShipMethod] ?? '').trim();
      if (val) rec.shipment_method = val;
    }
    if (cStyle !== -1) rec.style_description = String(row[cStyle] ?? '').trim() || null;
    if (cGender !== -1) rec.gender = String(row[cGender] ?? '').trim() || null;
    if (cOrderType !== -1) rec.order_type = String(row[cOrderType] ?? '').trim() || null;
    if (Object.keys(sizes).length > 0) rec.sizes = sizes;
    if (finalQty !== undefined) rec.quantity_prs = finalQty;
    if (cCrd !== -1) {
      const crdVal = toDateStr(row[cCrd]);
      if (crdVal !== null) rec.crd = crdVal;
    }
    if (swedDate !== undefined && swedDate !== null) {
      rec.ship_window_end_date = swedDate;
      rec.swed_month = formatSwedMonth(swedDate);
    }
    if (cUnitPrice !== -1) {
      const p = toNum(row[cUnitPrice]);
      if (p !== null) rec.unit_price_usd = p;
    }
    if (cHts !== -1) rec.hts_code = String(row[cHts] ?? '').trim() || null;
    if (cSeason !== -1) rec.season = String(row[cSeason] ?? '').trim() || null;
    if (cPoCat !== -1) rec.po_category = String(row[cPoCat] ?? '').trim() || null;
    if (cVendor !== -1) rec.vendor_name = String(row[cVendor] ?? '').trim() || 'WSV';
    if (cBuyer !== -1) rec.buyer_name = String(row[cBuyer] ?? '').trim() || null;
    if (cFinalDest !== -1) rec.final_destination_nxs = String(row[cFinalDest] ?? '').trim() || null;
    if (cRemark !== -1) rec.remark = String(row[cRemark] ?? '').trim() || null;
    if (cOrderReceiveDate !== -1) {
      const ordDate = toDateStr(row[cOrderReceiveDate]);
      if (ordDate !== null) rec.order_receive_date = ordDate;
    }

    results.push(rec);
  }

  return results;
}

export function diffTotalBalance(
  incomingList: Partial<ShippingRecord>[],
  existingList: ShippingRecord[],
  sheetInfo?: TotalBalanceSheetInfo
): DiffItem[] {
  const existingMap = new Map<string, ShippingRecord>();
  for (const r of existingList) {
    existingMap.set(r.factory_po_number.trim().toLowerCase(), r);
  }

  const compareFields: Array<{ key: keyof ShippingRecord; label: string }> = [
    { key: 'po_number', label: 'Customer PO' },
    { key: 'buyer_item_number', label: 'Buyer Item' },
    { key: 'color_description', label: 'Color' },
    { key: 'destination_country', label: 'Destination' },
    { key: 'warehouse_code', label: 'Warehouse' },
    { key: 'shipment_method', label: 'Ship Method' },
    { key: 'quantity_prs', label: 'Quantity' },
    { key: 'order_receive_date', label: 'Order receive date' },
    { key: 'crd', label: 'CRD' },
    { key: 'ship_window_end_date', label: 'SWED' },
    { key: 'unit_price_usd', label: 'Unit Price' },
  ];

  const items: DiffItem[] = [];
  const incomingKeys = new Set<string>();
  for (const inc of incomingList) {
    const fpo = String(inc.factory_po_number ?? '').trim();
    if (!fpo) continue;
    incomingKeys.add(fpo.toLowerCase());
    const old = existingMap.get(fpo.toLowerCase());

    if (!old) {
      items.push({
        factory_po_number: fpo,
        status: 'new',
        incoming: inc,
        changes: [],
      });
      continue;
    }

    const changes: DiffChange[] = [];
    for (const { key, label } of compareFields) {
      if (inc[key] === undefined) continue;
      const oVal = String(old[key] ?? '').trim();
      const nVal = String(inc[key] ?? '').trim();
      if (oVal !== nVal) {
        changes.push({ label, oldVal: oVal || '(empty)', newVal: nVal || '(empty)' });
      }
    }

      if (inc.sizes !== undefined) {
        const oldSizes = old.sizes || {};
        const newSizes = inc.sizes || {};
        const allSizeKeys = Array.from(new Set([...Object.keys(oldSizes), ...Object.keys(newSizes)])).sort(
          (a, b) => Number(a) - Number(b)
        );
        const diffOld: string[] = [];
        const diffNew: string[] = [];
        for (const sz of allSizeKeys) {
          const ov = Number(oldSizes[sz] ?? 0);
          const nv = Number(newSizes[sz] ?? 0);
          if (ov !== nv) {
            diffOld.push(`${sz}:${ov}`);
            diffNew.push(`${sz}:${nv}`);
          }
        }
        if (diffOld.length > 0) {
          changes.push({
            label: 'Sizes',
            oldVal: diffOld.join(', '),
            newVal: diffNew.join(', '),
          });
        }
      }

    items.push({
      factory_po_number: fpo,
      status: changes.length > 0 ? 'changed' : 'same',
      incoming: {
        ...old,
        ...inc,
        invoice_no: old.invoice_no,
        invoice_date: old.invoice_date,
        ctns: old.ctns,
        nw_kgs: old.nw_kgs,
        gw_kgs: old.gw_kgs,
        cbm: old.cbm,
        actual_ship_date: old.actual_ship_date,
        extra_cost_usd: old.extra_cost_usd,
        received_amount_usd: old.received_amount_usd,
        payment_status: old.payment_status,
        old_swed: old.old_swed,
      },
      changes,
    });
  }

  const newFpos = items
    .filter((i) => i.status === 'new')
    .map((i) => i.factory_po_number);

  const shippedOnWeb = new Set<string>();
  for (const r of existingList) {
    const st = String(r.old_swed ?? (r as any).shipment_status ?? (r as any).status ?? '').trim().toLowerCase();
    if (st === 'shipped') {
      shippedOnWeb.add(String(r.factory_po_number ?? '').trim().toLowerCase());
    }
  }

  for (const old of existingList) {
    const fpo = String(old.factory_po_number ?? '').trim();
    if (!fpo) continue;
    const key = fpo.toLowerCase();
    const st = String(old.old_swed ?? (old as any).shipment_status ?? (old as any).status ?? '').trim().toLowerCase();
    if (st === 'cancelled' || st === 'deleted' || st === 'shipped') continue;
    if (incomingKeys.has(key)) continue;

    if (sheetInfo?.shippedSet.has(key)) {
      const already = shippedOnWeb.has(key);
      items.push({
        factory_po_number: fpo,
        status: 'moved_shipped',
        alreadyInShipped: already,
        note: already ? 'Đã có trong Shipped' : 'Có trong sheet Shipped',
        incoming: {},
        changes: [],
      });
      continue;
    }

    if (sheetInfo?.cancelledSet.has(key)) {
      items.push({
        factory_po_number: fpo,
        status: 'moved_cancelled',
        note: 'Có trong sheet Cancelled',
        incoming: {},
        changes: [],
      });
      continue;
    }

    const splitMatches = newFpos.filter(
      (nf) => nf.toLowerCase().startsWith(key) && nf.length > fpo.length
    );

    items.push({
      factory_po_number: fpo,
      status: 'removed',
      note: splitMatches.length > 0 ? `SPLIT → ${splitMatches.join(', ')}` : undefined,
      incoming: {},
      changes: [],
    });
  }

  return items;
}

/**
 * Quét động file Packing List (PP_*.xlsx):
 * - Duyệt TẤT CẢ các sheet, tìm sheet có chứa dòng Summary ("Quantity (pair)" / "No. of cartons"...)
 * - Tìm cột TOTAL (trên 1-3 dòng tiêu đề ngay phía trên dòng Quantity)
 * - Đọc thẳng 5 dòng Summary (fallback ô số hợp lệ cuối cùng bên phải nếu ô TOTAL bị trống/lệch)
 * - Dừng ngay trước dòng "Details packing list"
 * - Lấy Factory PO ưu tiên từ cột Factory PO Number (KHÔNG nhầm với PO Number) hoặc từ tên file PP_<WSV...>
 */
export async function parsePackingListWithSizes(file: File): Promise<PackingListCheckResult | null> {
  try {
    const buffer = await file.arrayBuffer();
    const wb = XLSX.read(buffer, { type: 'array', cellDates: false });

    // Ưu tiên tuyệt đối sheet 'Template' (tránh đọc nhầm sheet 'General' khi 'General' đứng đầu)
    let rows: unknown[][] = [];
    const templateName = wb.SheetNames.find((n) => n.trim().toLowerCase() === 'template');
    if (templateName) {
      rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[templateName], { header: 1, defval: '' });
    } else {
      for (const sName of wb.SheetNames) {
        if (sName.trim().toLowerCase() === 'general') continue;
        const candidateWs = wb.Sheets[sName];
        const candidateRows = XLSX.utils.sheet_to_json<unknown[]>(candidateWs, { header: 1, defval: '' });
        const hasTotal = candidateRows.slice(0, 20).some((row) =>
          (row || []).some((v) => normKey(v) === 'total' || normKey(v) === 'ttl')
        );
        const hasQty = candidateRows.slice(0, 40).some((row) => {
          const txt = (row || []).map((v) => normKey(v)).join(' ');
          return txt.includes('quantity') && (txt.includes('pair') || txt.includes('qty'));
        });
        if (hasTotal && hasQty) {
          rows = candidateRows;
          break;
        }
      }
    }
    if (rows.length === 0) {
      const ws = wb.Sheets[wb.SheetNames[0]];
      rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
    }

    let factoryPo = '';
    let ctns: number | null = null;
    let nw: number | null = null;
    let gw: number | null = null;
    let cbm: number | null = null;
    let totalQty: number | null = null;
    const sizes: Record<string, number> = {};

    const getRowTotal = (row: unknown[], totalCol: number): number | null => {
      if (totalCol !== -1 && totalCol < row.length) {
        const v = toNum(row[totalCol]);
        if (v !== null) return v;
      }
      for (let c = row.length - 1; c >= 4; c--) {
        const v = toNum(row[c]);
        if (v !== null) return v;
      }
      return null;
    };

    let qtyRowIdx = -1;
    let totalCol = -1;
    let fpoCol = -1;

    for (let r = 0; r < Math.min(rows.length, 40); r++) {
      const row = rows[r] || [];
      const rowText = row.slice(0, 10).map((v) => normKey(v)).join(' ');
      if (rowText.includes('quantity') || rowText.includes('qty')) {
        qtyRowIdx = r;
        for (let hr = Math.max(0, r - 3); hr < r; hr++) {
          const hRow = rows[hr] || [];
          for (let c = 0; c < hRow.length; c++) {
            const k = normKey(hRow[c]);
            if (k === 'total' || k === 'ttl') totalCol = c;
            if (fpoCol === -1 && FACTORY_PO_ALIASES.some((alias) => k === alias || k.includes(alias))) {
              fpoCol = c;
            }
          }
        }
        break;
      }
    }

    if (qtyRowIdx !== -1) {
      if (fpoCol !== -1) {
        const cand = String(rows[qtyRowIdx]?.[fpoCol] ?? '').trim();
        const candNorm = normKey(cand);
        if (cand && candNorm !== 'factory po number' && candNorm !== 'factory po') {
          factoryPo = cand;
        }
      }

      for (let r = qtyRowIdx; r < Math.min(rows.length, qtyRowIdx + 12); r++) {
        const row = rows[r] || [];
        const rowText = row.slice(0, 10).map((v) => normKey(v)).join(' ');
        if (rowText.includes('details packing list') || rowText.includes('detail packing list')) {
          break;
        }

        const val = getRowTotal(row, totalCol);
        if (totalQty === null && (rowText.includes('quantity') || rowText.includes('qty'))) {
          totalQty = val;
        } else if (ctns === null && (rowText.includes('no. of carton') || rowText.includes('carton') || rowText.includes('ctns'))) {
          ctns = val;
        } else if (nw === null && (rowText.includes('net weight') || rowText.includes('n.w'))) {
          nw = val;
        } else if (gw === null && (rowText.includes('gross weight') || rowText.includes('g.w'))) {
          gw = val;
        } else if (cbm === null && (rowText.includes('volume') || rowText.includes('cbm'))) {
          cbm = val;
        }
      }
    }

    if (!factoryPo) {
      const m = file.name.match(/^PP[_\-\s]+([A-Za-z0-9\-]+)/i);
      if (m && m[1]) factoryPo = m[1].trim();
    }
    if (!factoryPo) return null;

    const roundTo = (v: number | null, dec: number): number | null => {
      if (v === null || !Number.isFinite(v)) return null;
      const factor = Math.pow(10, dec);
      return Math.round(v * factor) / factor;
    };

    return {
      fileName: file.name,
      factory_po_number: factoryPo,
      ctns,
      nw_kgs: roundTo(nw, 2),
      gw_kgs: roundTo(gw, 2),
      cbm: roundTo(cbm, 3),
      quantity_prs: totalQty,
      sizes,
    };
  } catch (err) {
    console.error('parsePackingListWithSizes error:', file.name, err);
    return null;
  }
}

export function exportShippingSummary(records: ShippingRecord[], format: 'xlsx' | 'csv' = 'xlsx',
  historyRows?: Array<Record<string, any>>) {
  const headers = [
    'SWED month', 'Invoice number', 'Invoice date', 'Customer PO Number', 'Factory PO Number',
    'Buyer Item Number', 'Color Description', 'Destination Country', 'Warehouse Code', 'Shipment method',
    'Style Description', 'Gender', 'Order Type',
    ...SIZE_COLUMNS,
    'Quantity (prs)', 'CTNS', 'N.W (kgs)', 'G.W (kgs)', 'CBM',
    'Cargo ready date (CRD)', 'Ship Window End Date', 'Actual Ship Date',
    'Unit price (usd)', 'Total FOB amount', 'Extra cost (usd)', 'Nexus invoice amount (usd)',
    'Received amount (usd)', 'Payment status', 'HTS Code', 'Season', 'PO Category',
    'Vendor name', 'Buyer Name', 'Final destination_Nxs', 'Remark',
  ];

  const dataRows = records.map((r) => [
    formatSwedMonth(r.ship_window_end_date) ?? r.swed_month ?? '',
    r.invoice_no ?? '',
    formatDateDisplay(r.invoice_date || subtractWorkingDays(r.ship_window_end_date, 4) || ''),
    r.po_number ?? '',
    r.factory_po_number ?? '',
    r.buyer_item_number ?? '',
    r.color_description ?? '',
    r.destination_country ?? '',
    r.warehouse_code ?? '',
    r.shipment_method ?? '',
    r.style_description ?? '',
    r.gender ?? '',
    r.order_type ?? '',
    ...SIZE_COLUMNS.map((sz) => r.sizes?.[sz] ?? ''),
    r.quantity_prs ?? 0,
    r.ctns ?? '',
    r.nw_kgs !== null && r.nw_kgs !== undefined ? Number(r.nw_kgs).toFixed(2) : '',
    r.gw_kgs !== null && r.gw_kgs !== undefined ? Number(r.gw_kgs).toFixed(2) : '',
    r.cbm !== null && r.cbm !== undefined ? Number(r.cbm).toFixed(3) : '',
    formatDateDisplay(r.crd),
    formatDateDisplay(r.ship_window_end_date),
    formatDateDisplay(r.actual_ship_date),
    r.unit_price_usd ?? 0,
    calcTotalFob(r),
    r.extra_cost_usd ?? 0,
    calcNexusInvoice(r),
    r.received_amount_usd ?? 0,
    r.payment_status ?? '',
    r.hts_code ?? '',
    r.season ?? '',
    r.po_category ?? '',
    r.vendor_name ?? 'WSV',
    r.buyer_name ?? '',
    r.final_destination_nxs ?? '',
    r.remark ?? '',
  ]);

  const ws = XLSX.utils.aoa_to_sheet([headers, ...dataRows]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Shipping Summary');
  const today = new Date().toISOString().slice(0, 10);
  if (format === 'csv') {
    XLSX.writeFile(wb, `Shipping_Summary_${today}.csv`, { bookType: 'csv' });
  } else {
    // === SHEET 2: Delivery_History (giong chuan Shipment Tracking) ===
    const histHeaders = [
      'PO Category',
      'Invoice No.',
      'Factory PO',
      'Customer PO',
      'Buyer Item',
      'Color',
      'MODEL',
      'Gender',
      'Batch #',
      'DN No.',
      'Actual Ship Date',
      'Shipped Qty (prs)',
      'CTNS',
      'PO Status',
    ];

    const histDataRows: any[][] = (Array.isArray(historyRows) ? historyRows : []).map((h, idx) => [
      h.poCategory ?? h.po_category ?? 'Bulk',
      h.invoiceNo ?? h.invoice_no ?? '',
      h.fpo ?? h.factory_po ?? '',
      h.customerPo ?? h.po_number ?? '',
      h.buyerItem ?? h.buyer_item_number ?? '',
      h.color ?? '',
      h.model ?? h.style ?? '',
      h.gender ?? '',
      h.batchNo ?? h.batch_no ?? idx + 1,
      h.dnNo ?? h.dn_no ?? '',
      String(h.actualShipDate ?? h.delivery_date ?? '').slice(0, 10),
      Number(h.shippedQty ?? h.qty ?? 0) || 0,
      h.ctns !== undefined && h.ctns !== null && h.ctns !== '' ? Number(h.ctns) || '' : '',
      h.poStatus ?? h.status ?? '',
    ]);

    const histAoa: any[][] = [
      ['DELIVERY HISTORY (DETAILED BY BATCH / DN)'],
      [`Updated: ${new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }).replace(/ /g, '-')}`],
      [],
      histHeaders,
      ...histDataRows,
    ];

    if (histDataRows.length > 0) {
      const lastDataRow = 4 + histDataRows.length;
      histAoa.push([
        'TOTAL',
        '', '', '', '', '', '', '', '', '', '',
        { t: 'n', f: `SUM(L5:L${lastDataRow})` },
        { t: 'n', f: `SUM(M5:M${lastDataRow})` },
        '',
      ]);
    }

    const wsHist = XLSX.utils.aoa_to_sheet(histAoa);
    wsHist['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 13 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 13 } },
    ];
    if (histDataRows.length > 0) {
      const totalRow0 = 4 + histDataRows.length;
      wsHist['!merges'].push({ s: { r: totalRow0, c: 0 }, e: { r: totalRow0, c: 10 } });
      wsHist['!autofilter'] = { ref: `A4:N${totalRow0}` };
    }
    wsHist['!cols'] = [
      { wch: 12 }, { wch: 15 }, { wch: 18 }, { wch: 21 },
      { wch: 16 }, { wch: 16 }, { wch: 22 }, { wch: 11 },
      { wch: 9 },  { wch: 16 }, { wch: 13 }, { wch: 14 },
      { wch: 9 },  { wch: 12 },
    ];

    XLSX.utils.book_append_sheet(wb, wsHist, 'Delivery_History');
    XLSX.writeFile(wb, `Shipping_Summary_${today}.xlsx`);
  }
}

export interface TotalBalanceSheetInfo {
  shippedSet: Set<string>;
  cancelledSet: Set<string>;
}

function extractSheetPoSet(wb: XLSX.WorkBook, keywords: string[]): Set<string> {
  const result = new Set<string>();
  const matchedSheets = wb.SheetNames.filter((name) => {
    const low = name.trim().toLowerCase();
    return keywords.some((kw) => low.includes(kw));
  });

  for (const sheetName of matchedSheets) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
    if (rows.length === 0) continue;

    let headerRowIdx = -1;
    let fpoColIdx = -1;

    for (let r = 0; r < Math.min(rows.length, 30); r++) {
      const row = rows[r] || [];
      const normCells = row.map((v) => normKey(v));
      const idx = normCells.findIndex((cell) =>
        FACTORY_PO_ALIASES.some((alias) => cell === alias || cell.includes(alias))
      );
      if (idx !== -1) {
        headerRowIdx = r;
        fpoColIdx = idx;
        break;
      }
    }

    if (headerRowIdx === -1 || fpoColIdx === -1) continue;

    for (let r = headerRowIdx + 1; r < rows.length; r++) {
      const raw = String((rows[r] || [])[fpoColIdx] ?? '').trim();
      if (raw) result.add(raw.toLowerCase());
    }
  }

  return result;
}

export async function parseTotalBalanceWithSheets(file: File): Promise<{
  records: Partial<ShippingRecord>[];
  sheetInfo: TotalBalanceSheetInfo;
}> {
  const records = await parseTotalBalance(file);
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  const shippedSet = extractSheetPoSet(wb, ['shipped']);
  const cancelledSet = extractSheetPoSet(wb, ['cancelled', 'canceled']);
  return { records, sheetInfo: { shippedSet, cancelledSet } };
}