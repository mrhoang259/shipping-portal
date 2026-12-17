import * as XLSX from 'xlsx';
import { ShippingRecord, SIZE_COLUMNS, calcTotalFob, calcNexusInvoice } from './supabase';

const norm = (val: unknown): string =>
  String(val ?? '')
    .toLowerCase()
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

const toDateStr = (val: unknown): string | null => {
  if (val === null || val === undefined || val === '') return null;
  if (val instanceof Date && !isNaN(val.getTime())) {
    return val.toISOString().slice(0, 10);
  }
  if (typeof val === 'number') {
    const parsed = XLSX.SSF.parse_date_code(val);
    if (parsed) {
      const m = String(parsed.m).padStart(2, '0');
      const d = String(parsed.d).padStart(2, '0');
      return `${parsed.y}-${m}-${d}`;
    }
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const dt = new Date(s);
  return isNaN(dt.getTime()) ? null : dt.toISOString().slice(0, 10);
};

// Tự động tính SWED month từ Ship Window End Date -> định dạng text "mm.yyyy"
export const formatSwedMonth = (dateStr: string | null | undefined): string | null => {
  if (!dateStr) return null;
  const s = String(dateStr).trim();
  const match = s.match(/^(\d{4})-(\d{2})-\d{2}/);
  if (match) return `${match[2]}.${match[1]}`;
  const dt = new Date(s);
  if (isNaN(dt.getTime())) return null;
  const mm = String(dt.getMonth() + 1).padStart(2, '0');
  const yyyy = dt.getFullYear();
  return `${mm}.${yyyy}`;
};

// Tính Invoice date = Ship Window End Date - 4 working days (bỏ Thứ 7 & Chủ Nhật)
export const subtractWorkingDays = (dateStr: string | null | undefined, days = 4): string | null => {
  if (!dateStr) return null;
  const s = String(dateStr).trim();
  const match = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  const dt = match
    ? new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])))
    : new Date(s);
  if (isNaN(dt.getTime())) return null;

  let remaining = days;
  while (remaining > 0) {
    dt.setUTCDate(dt.getUTCDate() - 1);
    const day = dt.getUTCDay(); // 0 = Chủ Nhật, 6 = Thứ 7
    if (day !== 0 && day !== 6) {
      remaining--;
    }
  }
  return dt.toISOString().slice(0, 10);
};

// 1. Đọc Total Balance (sheet CMH3-Tango)
export async function parseTotalBalance(file: File): Promise<Partial<ShippingRecord>[]> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellDates: true });
  const sheetName =
    wb.SheetNames.find((n) => norm(n).includes('cmh3-tango')) || wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const rows: unknown[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

  let headerRowIdx = -1;
  for (let i = 0; i < Math.min(rows.length, 20); i++) {
    const line = rows[i].map(norm);
    if (line.some((c) => c.includes("wsv's po") || c === 'factory po number')) {
      headerRowIdx = i;
      break;
    }
  }
  if (headerRowIdx === -1) {
    throw new Error('Không tìm thấy dòng tiêu đề chứa cột "WSV\'S PO" trong sheet CMH3-Tango.');
  }

  const headers = rows[headerRowIdx].map(norm);
  const findCol = (candidates: string[]) =>
    headers.findIndex((h) => candidates.some((c) => h === c || h.includes(c)));

  const colMap = {
    buyer: findCol(['buyer']),
    season: findCol(['season']),
    price: findCol(['price']),
    orderType: findCol(['order type']),
    poCategory: findCol(['po category']),
    htsCode: findCol(['hts code', 'hts']),
    factoryPo: findCol(["wsv's po", 'factory po']),
    customerPo: findCol(['customer po']),
    buyerItem: findCol(['buyer item']),
    color: findCol(['color way', 'color description']),
    country: findCol(['country']),
    warehouse: findCol(['warehouse']),
    mos: findCol(['mos', 'shipment method']),
    model: findCol(['model', 'style description']),
    gender: findCol(['gender']),
    total: findCol(['total', 'quantity']),
    crd: findCol(['requested date', 'exgo date', 'crd']),
    shipWindow: findCol(['ship window end date']),
    finalDest: findCol(['final destination']),
    remark: findCol(['remark']),
  };

  // Dò các cột size UK (từ 3 đến 14) - quét trực tiếp giữa "Size UK" và "TOTAL"
  const sizeCols: Record<string, number> = {};
  const sizeUkIdx = headers.findIndex((h) => h.includes('size uk'));
  const totalIdx = headers.findIndex((h) => h === 'total' || h.includes('quantity'));
  const startSearch = sizeUkIdx >= 0 ? sizeUkIdx + 1 : 0;
  const endSearch = totalIdx > startSearch ? totalIdx : headers.length;

  for (let idx = startSearch; idx < endSearch; idx++) {
    const rawH = String(rows[headerRowIdx][idx] ?? '').trim();
    const cleaned = rawH.replace(/,/g, '.').replace(/[^\d.]/g, '');
    const num = Number(cleaned);
    if (cleaned !== '' && Number.isFinite(num)) {
      const key = String(num);
      if (SIZE_COLUMNS.includes(key)) {
        sizeCols[key] = idx;
      }
    }
  }

  const results: Partial<ShippingRecord>[] = [];
  for (let r = headerRowIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    const fpo = String(row[colMap.factoryPo] ?? '').trim();
    if (!fpo || norm(fpo).includes('size us')) continue;

    const sizes: Record<string, number> = {};
    let sumSize = 0;
    for (const sz of SIZE_COLUMNS) {
      const idx = sizeCols[sz];
      const q = idx !== undefined ? toNum(row[idx]) : null;
      if (q && q > 0) {
        sizes[sz] = q;
        sumSize += q;
      }
    }

    const totalFromCol = colMap.total >= 0 ? toNum(row[colMap.total]) : null;
    const qty = totalFromCol !== null && totalFromCol > 0 ? totalFromCol : sumSize;
    const shipWindowDate = colMap.shipWindow >= 0 ? toDateStr(row[colMap.shipWindow]) : null;

    results.push({
      factory_po_number: fpo,
      customer_po_number: colMap.customerPo >= 0 ? String(row[colMap.customerPo] ?? '').trim() || null : null,
      swed_month: formatSwedMonth(shipWindowDate),
      invoice_date: subtractWorkingDays(shipWindowDate, 4),
      buyer_item_number: colMap.buyerItem >= 0 ? String(row[colMap.buyerItem] ?? '').trim() || null : null,
      color_description: colMap.color >= 0 ? String(row[colMap.color] ?? '').trim() || null : null,
      destination_country: colMap.country >= 0 ? String(row[colMap.country] ?? '').trim() || null : null,
      warehouse_code: colMap.warehouse >= 0 ? String(row[colMap.warehouse] ?? '').trim() || null : null,
      shipment_method: colMap.mos >= 0 ? String(row[colMap.mos] ?? '').trim() || null : null,
      style_description: colMap.model >= 0 ? String(row[colMap.model] ?? '').trim() || null : null,
      gender: colMap.gender >= 0 ? String(row[colMap.gender] ?? '').trim() || null : null,
      order_type: colMap.orderType >= 0 ? String(row[colMap.orderType] ?? '').trim() || null : null,
      sizes,
      quantity_prs: qty,
      crd: colMap.crd >= 0 ? toDateStr(row[colMap.crd]) : null,
      ship_window_end_date: shipWindowDate,
      unit_price_usd: colMap.price >= 0 ? toNum(row[colMap.price]) ?? 0 : 0,
      hts_code: colMap.htsCode >= 0 ? String(row[colMap.htsCode] ?? '').trim() || null : null,
      season: colMap.season >= 0 ? String(row[colMap.season] ?? '').trim() || null : null,
      po_category: colMap.poCategory >= 0 ? String(row[colMap.poCategory] ?? '').trim() || null : null,
      vendor_name: 'WSV',
      buyer_name: colMap.buyer >= 0 ? String(row[colMap.buyer] ?? '').trim() || null : null,
      final_destination_nxs: colMap.finalDest >= 0 ? String(row[colMap.finalDest] ?? '').trim() || null : null,
      remark: colMap.remark >= 0 ? String(row[colMap.remark] ?? '').trim() || null : null,
    });
  }

  return results;
}

// 2. So sánh Diff giữa file Total Balance mới và dữ liệu trên Supabase
export interface DiffField {
  label: string;
  oldVal: string;
  newVal: string;
}

export interface DiffItem {
  factory_po_number: string;
  status: 'new' | 'changed' | 'same';
  incoming: Partial<ShippingRecord>;
  changes: DiffField[];
}

const COMPARE_FIELDS: { key: keyof ShippingRecord; label: string }[] = [
  { key: 'customer_po_number', label: 'Customer PO' },
  { key: 'swed_month', label: 'SWED Month' },
  { key: 'quantity_prs', label: 'Quantity (prs)' },
  { key: 'unit_price_usd', label: 'Unit Price' },
  { key: 'crd', label: 'CRD' },
  { key: 'ship_window_end_date', label: 'Ship Window' },
  { key: 'destination_country', label: 'Country' },
  { key: 'warehouse_code', label: 'Warehouse' },
  { key: 'shipment_method', label: 'MOS' },
  { key: 'hts_code', label: 'HTS Code' },
  { key: 'color_description', label: 'Color' },
  { key: 'final_destination_nxs', label: 'Final Destination' },
  { key: 'remark', label: 'Remark' },
];

export function diffTotalBalance(
  incomingList: Partial<ShippingRecord>[],
  existingList: ShippingRecord[]
): DiffItem[] {
  const existingMap = new Map(existingList.map((r) => [r.factory_po_number, r]));

  return incomingList.map((inc) => {
    const fpo = inc.factory_po_number!;
    const old = existingMap.get(fpo);
    if (!old) {
      return { factory_po_number: fpo, status: 'new', incoming: inc, changes: [] };
    }
    const changes: DiffField[] = [];
    for (const f of COMPARE_FIELDS) {
      const ov = String(old[f.key] ?? '').trim();
      const nv = String(inc[f.key] ?? '').trim();
      if (ov !== nv) {
        changes.push({ label: f.label, oldVal: ov || '(trống)', newVal: nv || '(trống)' });
      }
    }

    const oldSizes = JSON.stringify(old.sizes || {});
    const newSizes = JSON.stringify(inc.sizes || {});
    if (oldSizes !== newSizes) {
      changes.push({
        label: 'Dải size',
        oldVal: Object.keys(old.sizes || {}).length ? `${Object.keys(old.sizes || {}).length} size` : '(trống)',
        newVal: Object.keys(inc.sizes || {}).length ? `${Object.keys(inc.sizes || {}).length} size` : '(trống)',
      });
    }

    return {
      factory_po_number: fpo,
      status: changes.length > 0 ? 'changed' : 'same',
      incoming: inc,
      changes,
    };
  });
}

// 3. Đọc Packing List (sheet Template) lấy Factory PO, CTNS, N.W, G.W, CBM
export interface PackingListSummary {
  factory_po_number: string;
  ctns: number | null;
  nw_kgs: number | null;
  gw_kgs: number | null;
  cbm: number | null;
  fileName: string;
}

export async function parsePackingListFile(file: File): Promise<PackingListSummary | null> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  const sheetName =
    wb.SheetNames.find((n) => norm(n) === 'template') || wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const rows: unknown[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

  let factoryPo = '';
  let totalCol = -1;
  let ctns: number | null = null;
  let nw: number | null = null;
  let gw: number | null = null;
  let cbm: number | null = null;

  for (let r = 0; r < rows.length; r++) {
    const line = rows[r].map(norm);
    if (!factoryPo) {
      const poIdx = line.findIndex((c) => c.includes('factory po'));
      if (poIdx >= 0 && r + 1 < rows.length) {
        factoryPo = String(rows[r + 1][poIdx] ?? '').trim();
        const tIdx = line.findIndex((c) => c === 'total');
        if (tIdx >= 0) totalCol = tIdx;
      }
    }
    if (line.some((c) => c.includes('no. of cartons')) && totalCol >= 0) {
      ctns = toNum(rows[r][totalCol]);
    }
    if (line.some((c) => c.includes('net weight')) && totalCol >= 0) {
      nw = toNum(rows[r][totalCol]);
    }
    if (line.some((c) => c.includes('gross weight')) && totalCol >= 0) {
      gw = toNum(rows[r][totalCol]);
    }
    if (line.some((c) => c.includes('volume (cbm)')) && totalCol >= 0 && cbm === null) {
      cbm = toNum(rows[r][totalCol]);
    }
  }

  if (!factoryPo) return null;
  return {
    factory_po_number: factoryPo,
    ctns,
    nw_kgs: nw,
    gw_kgs: gw,
    cbm,
    fileName: file.name,
  };
}

// 4. Xuất file Excel / CSV đúng 57 cột chuẩn của Summary template.xlsx
export function exportShippingSummary(rows: ShippingRecord[], format: 'xlsx' | 'csv') {
  const headers: string[] = [
    'SWED month', 'Invoice number', 'Invoice date', 'Customer PO Number', 'Factory PO Number',
    'Buyer Item Number', 'Color Description', 'Destination Country', 'Warehouse Code', 'Shipment method',
    'Style Description', 'Gender', 'Order Type',
    ...SIZE_COLUMNS,
    'Quantity (prs)', 'CTNS', 'N.W (kgs)', 'G.W (kgs)', 'CBM',
    'Cargo ready date (CRD)', 'Ship Window End Date', 'Actual Ship Date',
    'Unit price (usd)', 'Total FOB amount', 'Extra cost (usd)', 'Nexus invoice amount (usd)',
    'Received amount (usd)', 'Payment status', 'HTS Code', 'Season', 'PO Category',
    'Vendor name', 'Buyer Name', 'Final destination_Nxs', 'Shipped', 'Remark',
  ];

  const dataRows: unknown[][] = rows.map((r) => {
    const swedMonth = r.ship_window_end_date
      ? formatSwedMonth(r.ship_window_end_date) ?? ''
      : r.swed_month ?? '';
    const invDate = r.invoice_date || subtractWorkingDays(r.ship_window_end_date, 4) || '';

    return [
      swedMonth,
      r.invoice_number ?? '',
      invDate,
      r.customer_po_number ?? '',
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
      r.nw_kgs ?? '',
      r.gw_kgs ?? '',
      r.cbm ?? '',
      r.crd ?? '',
      r.ship_window_end_date ?? '',
      r.actual_ship_date ?? '',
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
      r.old_swed === 'Shipped' ? 'Shipped' : '',
      r.remark ?? '',
    ];
  });

  // Dùng aoa_to_sheet để giữ NGUYÊN 100% thứ tự 57 cột (không bị JS đẩy các cột số 3,4,5... lên đầu)
  const ws = XLSX.utils.aoa_to_sheet([headers, ...dataRows]);

  // Ép cột SWED month (cột A, index 0) luôn là định dạng Text thuần (@)
  for (let r = 1; r <= dataRows.length; r++) {
    const cellAddr = XLSX.utils.encode_cell({ r, c: 0 });
    if (ws[cellAddr] && ws[cellAddr].v !== '') {
      ws[cellAddr].t = 's';
      ws[cellAddr].z = '@';
    }
  }

  // Bật AutoFilter trên dòng tiêu đề
  const lastColLetter = XLSX.utils.encode_col(headers.length - 1);
  ws['!autofilter'] = { ref: `A1:${lastColLetter}${dataRows.length + 1}` };

  // Đặt độ rộng cột gọn gàng giống template mẫu
  ws['!cols'] = headers.map((h, i) => {
    if (i >= 13 && i < 13 + SIZE_COLUMNS.length) return { wch: 5 };
    if (h === 'Final destination_Nxs') return { wch: 34 };
    if (h === 'Style Description' || h === 'Remark') return { wch: 24 };
    if (h === 'Color Description') return { wch: 18 };
    if (h === 'SWED month' || h === 'Gender' || h === 'Order Type' || h === 'CTNS' || h === 'CBM' || h === 'Season') return { wch: 11 };
    return { wch: 14 };
  });

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');

  const today = new Date().toISOString().slice(0, 10);
  if (format === 'csv') {
    XLSX.writeFile(wb, `Shipping_Summary_${today}.csv`, { bookType: 'csv' });
  } else {
    XLSX.writeFile(wb, `Shipping_Summary_${today}.xlsx`);
  }
}
export interface PackingListCheckResult {
  fileName: string;
  factory_po_number: string;
  ctns: number | null;
  nw_kgs: number | null;
  gw_kgs: number | null;
  cbm: number | null;
  total_qty: number | null;
  sizes: Record<string, number>;
}

const normKey = (val: unknown): string =>
  String(val ?? '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');

const toNum = (val: unknown): number | null => {
  if (val === null || val === undefined || val === '') return null;
  const cleaned = String(val).replace(/,/g, '').trim();
  if (!cleaned) return null;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
};

/**
 * Quét động file Packing List (PP_*.xlsx):
 * - Lấy Factory PO (từ nội dung file hoặc fallback từ tên file PP_<PO>_...)
 * - Lấy CTNS, N.W, G.W, CBM, Total Qty
 * - Quét toàn bộ cột size khớp với SIZE_COLUMNS (hỗ trợ cả size số UK và M/W của US)
 */
export async function parsePackingListWithSizes(file: File): Promise<PackingListCheckResult | null> {
  try {
    const buffer = await file.arrayBuffer();
    const wb = XLSX.read(buffer, { type: 'array' });
    const sheetName = wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });

    let factoryPo = '';
    let ctns: number | null = null;
    let nw: number | null = null;
    let gw: number | null = null;
    let cbm: number | null = null;
    let totalQty: number | null = null;
    const sizes: Record<string, number> = {};

    // Chuẩn hóa danh sách size chuẩn để dò header không phân biệt hoa/thường
    const sizeLookup = new Map<string, string>();
    for (const sz of SIZE_COLUMNS) {
      sizeLookup.set(normKey(sz), sz);
      // Hỗ trợ bỏ số 0/khoảng trắng thừa hoặc dạng M3.5 -> m3.5
      sizeLookup.set(normKey(sz).replace(/\s+/g, ''), sz);
    }

    let headerRowIdx = -1;
    const colMap: Record<string, number> = {};
    const sizeColMap: Array<{ col: number; sizeKey: string }> = [];

    // 1. Dò dòng PO & dòng header động trong 40 dòng đầu
    for (let r = 0; r < Math.min(rows.length, 40); r++) {
      const row = rows[r] || [];
      let matchedSizeInRow = 0;
      const tempSizeCols: Array<{ col: number; sizeKey: string }> = [];

      for (let c = 0; c < row.length; c++) {
        const raw = String(row[c] ?? '').trim();
        const k = normKey(raw);
        if (!k) continue;

        // Dò Factory PO dạng "PO# : 123456" hoặc ô kế bên
        if (!factoryPo && (k.includes('factory po') || k === 'po#' || k === 'po no' || k === 'po no.' || k === 'po:')) {
          const inlineMatch = raw.match(/[:#]\s*([A-Za-z0-9\-_]+)/);
          if (inlineMatch && inlineMatch[1]) {
            factoryPo = inlineMatch[1].trim();
          } else {
            for (let nextC = c + 1; nextC < Math.min(row.length, c + 4); nextC++) {
              const cand = String(row[nextC] ?? '').trim();
              if (cand) {
                factoryPo = cand;
                break;
              }
            }
          }
        }

        // Dò cột size
        const matchedSz = sizeLookup.get(k) || sizeLookup.get(k.replace(/\s+/g, ''));
        if (matchedSz) {
          matchedSizeInRow++;
          tempSizeCols.push({ col: c, sizeKey: matchedSz });
        }
      }

      // Nếu dòng này có >= 2 cột size hoặc chứa các header tổng hợp -> xác định là dòng header bảng PL
      const rowText = row.map((v) => normKey(v)).join(' | ');
      const hasSummaryHeaders =
        (rowText.includes('ctns') || rowText.includes('carton') || rowText.includes('ctn')) &&
        (rowText.includes('n.w') || rowText.includes('nw') || rowText.includes('g.w') || rowText.includes('gw'));

      if (headerRowIdx === -1 && (matchedSizeInRow >= 2 || hasSummaryHeaders)) {
        headerRowIdx = r;
        sizeColMap.push(...tempSizeCols);
        for (let c = 0; c < row.length; c++) {
          const k = normKey(row[c]);
          if (!k) continue;
          if (colMap.ctns === undefined && (k === 'ctns' || k === 'ctn' || k.includes('carton') || k === 'pkgs')) colMap.ctns = c;
          if (colMap.nw === undefined && (k.includes('n.w') || k === 'nw' || k.includes('net weight'))) colMap.nw = c;
          if (colMap.gw === undefined && (k.includes('g.w') || k === 'gw' || k.includes('gross weight'))) colMap.gw = c;
          if (colMap.cbm === undefined && (k.includes('cbm') || k.includes('meas') || k.includes('cube'))) colMap.cbm = c;
          if (colMap.qty === undefined && (k.includes('qty') || k.includes('quantity') || k.includes('total prs') || k === 'prs' || k === 'pairs')) {
            colMap.qty = c;
          }
        }
      }
    }

    // 2. Fallback: nếu không tìm thấy PO trong sheet, lấy từ tên file (VD: PP_4500123456_xxx.xlsx)
    if (!factoryPo) {
      const m = file.name.match(/^PP[_\-\s]+([A-Za-z0-9\-]+)/i);
      if (m && m[1]) factoryPo = m[1].trim();
    }
    if (!factoryPo) return null;

    // 3. Đọc dòng TOTAL (hoặc cộng dồn các dòng dữ liệu bên dưới header)
    if (headerRowIdx !== -1) {
      let totalRowIdx = -1;
      for (let r = headerRowIdx + 1; r < rows.length; r++) {
        const row = rows[r] || [];
        const firstCells = row.slice(0, 6).map((v) => normKey(v)).join(' ');
        if (firstCells.includes('total')) {
          totalRowIdx = r;
          break;
        }
      }

      if (totalRowIdx !== -1) {
        const tr = rows[totalRowIdx] || [];
        if (colMap.ctns !== undefined) ctns = toNum(tr[colMap.ctns]);
        if (colMap.nw !== undefined) nw = toNum(tr[colMap.nw]);
        if (colMap.gw !== undefined) gw = toNum(tr[colMap.gw]);
        if (colMap.cbm !== undefined) cbm = toNum(tr[colMap.cbm]);
        if (colMap.qty !== undefined) totalQty = toNum(tr[colMap.qty]);

        for (const { col, sizeKey } of sizeColMap) {
          const val = toNum(tr[col]);
          if (val !== null && val !== 0) {
            sizes[sizeKey] = (sizes[sizeKey] || 0) + val;
          }
        }
      } else {
        // Không có dòng TOTAL rõ ràng -> cộng dồn các dòng dữ liệu
        let sumCtns = 0, hasCtns = false;
        let sumNw = 0, hasNw = false;
        let sumGw = 0, hasGw = false;
        let sumCbm = 0, hasCbm = false;
        let sumQty = 0, hasQty = false;

        for (let r = headerRowIdx + 1; r < rows.length; r++) {
          const row = rows[r] || [];
          const hasAnyData = row.some((v) => String(v ?? '').trim() !== '');
          if (!hasAnyData) continue;

          if (colMap.ctns !== undefined) {
            const v = toNum(row[colMap.ctns]);
            if (v !== null) { sumCtns += v; hasCtns = true; }
          }
          if (colMap.nw !== undefined) {
            const v = toNum(row[colMap.nw]);
            if (v !== null) { sumNw += v; hasNw = true; }
          }
          if (colMap.gw !== undefined) {
            const v = toNum(row[colMap.gw]);
            if (v !== null) { sumGw += v; hasGw = true; }
          }
          if (colMap.cbm !== undefined) {
            const v = toNum(row[colMap.cbm]);
            if (v !== null) { sumCbm += v; hasCbm = true; }
          }
          if (colMap.qty !== undefined) {
            const v = toNum(row[colMap.qty]);
            if (v !== null) { sumQty += v; hasQty = true; }
          }
          for (const { col, sizeKey } of sizeColMap) {
            const v = toNum(row[col]);
            if (v !== null && v !== 0) {
              sizes[sizeKey] = (sizes[sizeKey] || 0) + v;
            }
          }
        }

        if (hasCtns) ctns = Math.round(sumCtns * 100) / 100;
        if (hasNw) nw = Math.round(sumNw * 100) / 100;
        if (hasGw) gw = Math.round(sumGw * 100) / 100;
        if (hasCbm) cbm = Math.round(sumCbm * 1000) / 1000;
        if (hasQty) totalQty = sumQty;
      }

      // Nếu không có cột QTY nhưng có quét được size -> tự tính tổng từ size
      const sizeSum = Object.values(sizes).reduce((a, b) => a + b, 0);
      if (totalQty === null && sizeSum > 0) {
        totalQty = sizeSum;
      }
    }

    return {
      fileName: file.name,
      factory_po_number: factoryPo,
      ctns,
      nw_kgs: nw,
      gw_kgs: gw,
      cbm,
      total_qty: totalQty,
      sizes,
    };
  } catch (err) {
    console.error('parsePackingListWithSizes error:', file.name, err);
    return null;
  }
}