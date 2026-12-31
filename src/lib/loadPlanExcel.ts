import JSZip from 'jszip';
import { supabase } from '@/lib/supabase';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';

export interface LoadPlanRow {
  id?: string;
  swed_month: string | null;
  invoice_no: string | null;
  invoice_date: string | null;
  nexus_invoice_status: string | null;
  pp_number: string | null;
  document_folder_no: string | null;
  deadline_booking: string | null;
  vb_status_warning: string | null;
  vendor_booking_no: string | null;
  pts_status: string | null;
  pts_created_date: string | null;
  nexus_booking_tp: string | null;
  forwarder_name: string | null;
  forwarder_booking_no: string | null;
  fwd_booking_received_date: string | null;
  forwarder_bl_no: string | null;
  cutoff_time: string | null;
  shipment_status: string | null;
  nexus_pl_no: string | null;
  nexus_docs_upload: string | null;
  fty_remark: string | null;
  po_number: string | null;
  factory_po_number: string;
  buyer_item_number: string | null;
  color_description: string | null;
  destination_country: string | null;
  warehouse_code: string | null;
  style_description: string | null;
  gender: string | null;
  order_type: string | null;
  shipment_method: string | null;
  equip_type: string | null;
  fty_equip_remark: string | null;
  new_swed: string | null;
  late_vb_reason: string | null;
  quantity_prs: number;
  ctns: number | null;
  nw_kgs: number | null;
  gw_kgs: number | null;
  cbm: number | null;
  rtd: string | null;
  swed: string | null;
  est_crd_in_vb: string | null;
  actual_ship_date: string | null;
  unit_price_usd: number;
  total_fob_amount: number;
  extra_cost_usd: number;
  nexus_invoice_amount: number;
  hts_code: string | null;
  po_category: string | null;
  season: string | null;
  vendor_name: string | null;
  buyer_name: string | null;
  final_destination_nxs: string | null;
  vessel_flight_no: string | null;
  vessel_flight_etd: string | null;
  vessel_atd: string | null;
  container_no: string | null;
  seal_no: string | null;
  place_of_delivery: string | null;
  final_destination: string | null;
  si_vgm_cutoff: string | null;
  place_of_cfs_cy: string | null;
  cfs_cy_cutoff: string | null;
  exit_factory_datetime: string | null;
  fi_di_schedule: string | null;
  actual_fi_date: string | null;
  inspection_status: string | null;
  no_of_micro_pak: number | null;
}

const normKey = (v: unknown): string =>
  String(v ?? '')
    .trim()
    .toLowerCase()
    .replace(/\n/g, ' ')
    .replace(/\s+/g, ' ');

const toNum = (v: unknown): number | null => {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const cleaned = String(v).replace(/,/g, '').replace(/[^\d.\-]/g, '').trim();
  if (!cleaned || cleaned === '-') return null;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
};

const roundTo = (v: number | null | undefined, dec: number): number | null => {
  if (v === null || v === undefined || !Number.isFinite(v)) return null;
  const f = Math.pow(10, dec);
  return Math.round(v * f) / f;
};

const toStr = (v: unknown): string | null => {
  if (v === null || v === undefined) return null;
  const s = String(v).trim();
  return s === '' ? null : s;
};

const MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

const toDateStr = (v: unknown): string | null => {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number' && Number.isFinite(v)) {
    const p = XLSX.SSF.parse_date_code(Math.floor(v));
    if (p && p.y && p.m && p.d) {
      return `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`;
    }
    return null;
  }
  const s = String(v).trim();
  const ymd = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (ymd) {
    return `${ymd[1]}-${ymd[2].padStart(2, '0')}-${ymd[3].padStart(2, '0')}`;
  }
  const dt = new Date(s);
  if (!isNaN(dt.getTime())) {
    return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
  }
  return null;
};

/**
 * Chuẩn hóa giá trị ngày + giờ sang dạng "YYYY-MM-DD HH:mm" (giữ cả phần giờ lẻ của số serial Excel)
 */
export const toDateTimeStr = (v: unknown): string | null => {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number' && Number.isFinite(v)) {
    const p = XLSX.SSF.parse_date_code(v);
    if (p && p.y && p.m && p.d) {
      const hh = String(p.H ?? 0).padStart(2, '0');
      const mm = String(p.M ?? 0).padStart(2, '0');
      return `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')} ${hh}:${mm}`;
    }
    return null;
  }
  const s = String(v).trim();
  const fullMatch = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})[T\s]+(\d{1,2}):(\d{2})/);
  if (fullMatch) {
    return `${fullMatch[1]}-${fullMatch[2].padStart(2, '0')}-${fullMatch[3].padStart(2, '0')} ${fullMatch[4].padStart(2, '0')}:${fullMatch[5]}`;
  }
  const dmyTimeMatch = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})[\s/]+(\d{1,2}):(\d{2})/);
  if (dmyTimeMatch) {
    return `${dmyTimeMatch[3]}-${dmyTimeMatch[2].padStart(2, '0')}-${dmyTimeMatch[1].padStart(2, '0')} ${dmyTimeMatch[4].padStart(2, '0')}:${dmyTimeMatch[5]}`;
  }
  const dt = new Date(s);
  if (!isNaN(dt.getTime())) {
    const hh = String(dt.getHours()).padStart(2, '0');
    const mm = String(dt.getMinutes()).padStart(2, '0');
    return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')} ${hh}:${mm}`;
  }
  return toDateStr(v);
};

export function calcSwedMonth(swed: string | null | undefined): string | null {
  if (!swed || !/^\d{4}-\d{2}-\d{2}$/.test(swed)) return null;
  const [y, m] = swed.split('-');
  return `${m}.${y}`;
}

export function calcDeadlineBooking(
  swed: string | null | undefined,
  orderType?: string | null | undefined
): string | null {
  if (!swed || !/^\d{4}-\d{2}-\d{2}$/.test(swed)) return null;
  const [y, m, d] = swed.split('-').map(Number);
  const type = String(orderType ?? '').trim().toUpperCase();
  if (type === 'DIST') {
    const prevYear = m === 1 ? y - 1 : y;
    const prevMonth = m === 1 ? 12 : m - 1;
    return `${prevYear}-${String(prevMonth).padStart(2, '0')}-25`;
  }
  const dt = new Date(Date.UTC(y, m - 1, d));
  dt.setUTCDate(dt.getUTCDate() - 15);
  return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(dt.getUTCDate()).padStart(2, '0')}`;
}

export function calcVbWarning(deadline: string | null | undefined, ptsNo: string | null | undefined): string {
  if (!deadline) return '';
  if (ptsNo && String(ptsNo).trim() !== '') return 'BOOKED';
  const today = new Date();
  const todayUtc = Date.UTC(today.getFullYear(), today.getMonth(), today.getDate());
  const [y, m, d] = deadline.split('-').map(Number);
  const diffDays = Math.floor((Date.UTC(y, m - 1, d) - todayUtc) / 86400000);
  if (diffDays < 0) return 'OVERDUE';
  if (diffDays <= 3) return 'URGENT';
  return 'ON TRACK';
}

export function formatDateDisplay(dateStr: string | null | undefined): string {
  if (!dateStr) return '';
  const mFull = dateStr.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (mFull) {
    const [, y, m, d] = mFull;
    return `${d}-${MONTHS_SHORT[Number(m) - 1]}-${y}`;
  }
  return dateStr;
}

/**
 * Định dạng thời gian theo chuẩn "hh:mm / dd-mmm-yyyy"
 */
export function formatDateTimeDisplay(dtStr: string | null | undefined): string {
  if (!dtStr) return '';
  const mDt = dtStr.match(/^(\d{4})-(\d{2})-(\d{2})[T\s]+(\d{2}):(\d{2})/);
  if (mDt) {
    const [, y, m, d, hh, mm] = mDt;
    return `${hh}:${mm} / ${d}-${MONTHS_SHORT[Number(m) - 1]}-${y}`;
  }
  const dOnly = formatDateDisplay(dtStr);
  return dOnly ? `00:00 / ${dOnly}` : '';
}

export function formatDateSlash(dateStr: string | null | undefined): string {
  if (!dateStr || !/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) return dateStr ?? '';
  return dateStr.replace(/-/g, '/');
}

export interface ImportedHeaderInfo {
  colIndex: number;
  rawHeader: string;
  normHeader: string;
  mappedField: keyof LoadPlanRow | null;
}

export interface LoadPlanSchemaCheck {
  hasChanges: boolean;
  reordered: boolean;
  addedHeaders: string[];
  removedHeaders: string[];
  renamedHeaders: { from: string; to: string; field: keyof LoadPlanRow }[];
  importedHeaders: ImportedHeaderInfo[];
  summaryLines: string[];
}

export interface ParseLoadPlanResult {
  rows: LoadPlanRow[];
  schemaCheck: LoadPlanSchemaCheck;
  sheetName: string;
  importedHeaders: ImportedHeaderInfo[];
}

const KNOWN_FIELD_ALIASES: { field: keyof LoadPlanRow; aliases: string[] }[] = [
  { field: 'swed_month', aliases: ['swed month'] },
  { field: 'invoice_no', aliases: ['invoice number'] },
  { field: 'invoice_date', aliases: ['invoice date'] },
  { field: 'nexus_invoice_status', aliases: ['nexus invoice status'] },
  { field: 'pp_number', aliases: ['packing plan number (pp#)', 'packing plan'] },
  { field: 'document_folder_no', aliases: ['document folder no.', 'document folder no', 'sscc scanning'] },
  { field: 'deadline_booking', aliases: ['deadline booking'] },
  { field: 'vb_status_warning', aliases: ['vb status warning'] },
  { field: 'vendor_booking_no', aliases: ['vendor booking no. (pts#)', 'vendor booking'] },
  { field: 'pts_status', aliases: ['pts status'] },
  { field: 'pts_created_date', aliases: ['pts created date'] },
  { field: 'nexus_booking_tp', aliases: ['nexus booking (tp#)', 'tp#'] },
  { field: 'forwarder_name', aliases: ['forwarder name (lsp)', 'forwarder name'] },
  { field: 'forwarder_booking_no', aliases: ['forwarder booking#'] },
  { field: 'fwd_booking_received_date', aliases: ['fwd booking received date', 'forwarder booking received date'] },
  { field: 'forwarder_bl_no', aliases: ['forwarder b/l#', 'b/l#'] },
  { field: 'cutoff_time', aliases: ["cut off time (lsp's booking)", 'cut off time'] },
  { field: 'shipment_status', aliases: ['shipment status'] },
  { field: 'nexus_pl_no', aliases: ['nexus packing list no.'] },
  { field: 'nexus_docs_upload', aliases: ['nexus docs upload'] },
  { field: 'fty_remark', aliases: ['fty remark', 'factory remark'] },
  { field: 'po_number', aliases: ['po number'] },
  { field: 'factory_po_number', aliases: ['factory po number', 'wsv po number', 'fty po#'] },
  { field: 'buyer_item_number', aliases: ['buyer item number'] },
  { field: 'color_description', aliases: ['color description'] },
  { field: 'destination_country', aliases: ['destination country'] },
  { field: 'warehouse_code', aliases: ['warehouse code'] },
  { field: 'style_description', aliases: ['style description'] },
  { field: 'gender', aliases: ['gender'] },
  { field: 'order_type', aliases: ['order type'] },
  { field: 'shipment_method', aliases: ['shipment method'] },
  { field: 'equip_type', aliases: ['equip type', 'equipment type'] },
  { field: 'fty_equip_remark', aliases: ['fty equipment remark'] },
  { field: 'new_swed', aliases: ['new swed (exgo)', 'new swed'] },
  { field: 'late_vb_reason', aliases: ['late vb reason'] },
  { field: 'quantity_prs', aliases: ['quantity (prs)', 'prs'] },
  { field: 'ctns', aliases: ['ctns'] },
  { field: 'nw_kgs', aliases: ['n.w (kgs)', 'n.w'] },
  { field: 'gw_kgs', aliases: ['g.w (kgs)', 'g.w'] },
  { field: 'cbm', aliases: ['cbm'] },
  { field: 'rtd', aliases: ['requested ready date (rtd)', 'rtd'] },
  { field: 'swed', aliases: ['ship window end date', 'swed'] },
  { field: 'est_crd_in_vb', aliases: ['est cargo ready date in vb'] },
  { field: 'actual_ship_date', aliases: ['actual ship date'] },
  { field: 'unit_price_usd', aliases: ['unit price (usd)', 'unit price'] },
  { field: 'total_fob_amount', aliases: ['total fob amount'] },
  { field: 'extra_cost_usd', aliases: ['extra cost (usd)', 'extra cost'] },
  { field: 'nexus_invoice_amount', aliases: ['nexus invoice amount (usd)'] },
  { field: 'hts_code', aliases: ['hts code'] },
  { field: 'po_category', aliases: ['po category'] },
  { field: 'season', aliases: ['season'] },
  { field: 'vendor_name', aliases: ['vendor name'] },
  { field: 'buyer_name', aliases: ['buyer name'] },
  { field: 'final_destination_nxs', aliases: ['final destination_nxs'] },
  { field: 'vessel_flight_no', aliases: ['vessel or flight no.'] },
  { field: 'vessel_flight_etd', aliases: ['vessel or flight etd', 'etd'] },
  { field: 'vessel_atd', aliases: ['vessel or flight atd', 'atd'] },
  { field: 'container_no', aliases: ['Cont/Truck no.', 'cont/truck no.', 'cont/truck no'] },
  { field: 'seal_no', aliases: ['seal no.'] },
  { field: 'place_of_delivery', aliases: ['place of delivery'] },
  { field: 'final_destination', aliases: ['final destination'] },
  { field: 'si_vgm_cutoff', aliases: ['si/vgm cut-off date/time'] },
  { field: 'place_of_cfs_cy', aliases: ['place of cfs/cy drop off'] },
  { field: 'cfs_cy_cutoff', aliases: ['cfs/cy cut-off date/time'] },
  { field: 'exit_factory_datetime', aliases: ['exit factory date/time'] },
  { field: 'fi_di_schedule', aliases: ['fi/di schedule'] },
  { field: 'actual_fi_date', aliases: ['actual fi date'] },
  { field: 'inspection_status', aliases: ['inspection status'] },
  { field: 'no_of_micro_pak', aliases: ['no. of micro pak (strip)', 'micro pak'] },
];

function matchFieldByHeader(norm: string): keyof LoadPlanRow | null {
  if (!norm) return null;
  for (const item of KNOWN_FIELD_ALIASES) {
    if (item.aliases.includes(norm)) return item.field;
  }
  for (const item of KNOWN_FIELD_ALIASES) {
    if (item.aliases.some((a) => norm.includes(a))) return item.field;
  }
  return null;
}

export function compareLoadPlanSchema(
  importedHeaders: ImportedHeaderInfo[],
  baselineHeaders: ImportedHeaderInfo[] | null
): LoadPlanSchemaCheck {
  const cleanImp = importedHeaders.filter((h) => h.rawHeader !== '');
  const addedHeaders: string[] = [];
  const removedHeaders: string[] = [];
  const renamedHeaders: { from: string; to: string; field: keyof LoadPlanRow }[] = [];
  let reordered = false;

  if (!baselineHeaders || baselineHeaders.length === 0) {
    for (const h of cleanImp) {
      if (!h.mappedField) addedHeaders.push(h.rawHeader);
    }
    const summaryLines: string[] = [];
    if (addedHeaders.length > 0) {
      summaryLines.push(`Cột mới / chưa khớp tên chuẩn (${addedHeaders.length}): ${addedHeaders.join(', ')}`);
    }
    return {
      hasChanges: addedHeaders.length > 0,
      reordered: false,
      addedHeaders,
      removedHeaders,
      renamedHeaders,
      importedHeaders: cleanImp,
      summaryLines,
    };
  }

  const cleanBase = baselineHeaders.filter((h) => h.rawHeader !== '');
  const baseNormSet = new Set(cleanBase.map((h) => h.normHeader));
  const impNormSet = new Set(cleanImp.map((h) => h.normHeader));
  const baseByField = new Map<keyof LoadPlanRow, ImportedHeaderInfo>();
  for (const b of cleanBase) {
    if (b.mappedField && !baseByField.has(b.mappedField)) {
      baseByField.set(b.mappedField, b);
    }
  }

  for (const h of cleanImp) {
    if (!baseNormSet.has(h.normHeader)) {
      if (h.mappedField && baseByField.has(h.mappedField)) {
        const prev = baseByField.get(h.mappedField)!;
        if (prev.normHeader !== h.normHeader) {
          renamedHeaders.push({ from: prev.rawHeader, to: h.rawHeader, field: h.mappedField });
        } else {
          addedHeaders.push(h.rawHeader);
        }
      } else {
        addedHeaders.push(h.rawHeader);
      }
    }
  }

  for (const b of cleanBase) {
    if (!impNormSet.has(b.normHeader)) {
      const stillExistsByField = b.mappedField && cleanImp.some((i) => i.mappedField === b.mappedField);
      if (!stillExistsByField) {
        removedHeaders.push(b.rawHeader);
      }
    }
  }

  const commonBase = cleanBase.filter((b) => impNormSet.has(b.normHeader)).map((b) => b.normHeader);
  const commonImp = cleanImp.filter((i) => baseNormSet.has(i.normHeader)).map((i) => i.normHeader);
  if (commonBase.length === commonImp.length && commonBase.some((n, idx) => n !== commonImp[idx])) {
    reordered = true;
  }

  const summaryLines: string[] = [];
  if (reordered) summaryLines.push('Thứ tự các cột đã thay đổi so với lần trước.');
  if (addedHeaders.length > 0) summaryLines.push(`Cột thêm mới (${addedHeaders.length}): ${addedHeaders.join(', ')}`);
  if (removedHeaders.length > 0) summaryLines.push(`Cột bị bớt/ẩn đi (${removedHeaders.length}): ${removedHeaders.join(', ')}`);
  if (renamedHeaders.length > 0) {
    summaryLines.push(
      `Đổi tên header (${renamedHeaders.length}): ${renamedHeaders.map((r) => `"${r.from}" -> "${r.to}"`).join(', ')}`
    );
  }

  return {
    hasChanges: reordered || addedHeaders.length > 0 || removedHeaders.length > 0 || renamedHeaders.length > 0,
    reordered,
    addedHeaders,
    removedHeaders,
    renamedHeaders,
    importedHeaders: cleanImp,
    summaryLines,
  };
}

export async function parseFinalLoadPlanWithSchema(
  file: File,
  baselineHeaders: ImportedHeaderInfo[] | null
): Promise<ParseLoadPlanResult> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellDates: false });
  const sheetName =
    wb.SheetNames.find((n) => n.trim().toLowerCase() === 'final load plan') ||
    wb.SheetNames.find((n) => n.toLowerCase().includes('load plan')) ||
    wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  if (rows.length < 4) {
    throw new Error('File Load Plan không có đủ dòng tiêu đề hoặc dữ liệu.');
  }

  let headerIdx = -1;
  for (let r = 0; r < Math.min(rows.length, 4); r++) {
    const joined = (rows[r] || []).map((c) => normKey(c)).join(' | ');
    if (joined.includes('factory po number') || joined.includes('wsv po number') || joined.includes('po number')) {
      headerIdx = r;
      break;
    }
  }
  if (headerIdx === -1) {
    throw new Error('Không tìm thấy dòng tiêu đề hợp lệ trong sheet ' + sheetName);
  }

  const rawHeaderRow = rows[headerIdx] || [];
  const importedHeaders: ImportedHeaderInfo[] = rawHeaderRow.map((h, idx) => {
    const rawStr = String(h ?? '').replace(/\n/g, ' ').trim();
    const norm = normKey(h);
    return {
      colIndex: idx,
      rawHeader: rawStr,
      normHeader: norm,
      mappedField: matchFieldByHeader(norm),
    };
  });

  const schemaCheck = compareLoadPlanSchema(importedHeaders, baselineHeaders);

  const headers = importedHeaders.map((h) => h.normHeader);
  const findCol = (aliases: string[]): number => {
    for (const a of aliases) {
      const i = headers.findIndex((h) => h === a);
      if (i !== -1) return i;
    }
    for (const a of aliases) {
      const i = headers.findIndex((h) => h !== '' && h.includes(a));
      if (i !== -1) return i;
    }
    return -1;
  };

  const cInv = findCol(['invoice number']);
  const cInvDate = findCol(['invoice date']);
  const cNexInvStat = findCol(['nexus invoice status']);
  const cPp = findCol(['packing plan number (pp#)', 'packing plan']);
  const cSscc = findCol(['sscc scanning']);
  const cPts = findCol(['vendor booking no. (pts#)', 'vendor booking']);
  const cPtsStat = findCol(['pts status']);
  const cPtsDate = findCol(['pts created date']);
  const cTp = findCol(['nexus booking (tp#)', 'tp#']);
  const cLsp = findCol(['forwarder name (lsp)', 'forwarder name']);
  const cFwdBk = findCol(['forwarder booking#']);
  const cFwdBkDate = findCol(['fwd booking received date', 'forwarder booking received date']);
  const cBl = findCol(['forwarder b/l#', 'b/l#']);
  const cCutoff = findCol(["cut off time (lsp's booking)", 'cut off time']);
  const cShipStat = findCol(['shipment status']);
  const cNexPl = findCol(['nexus packing list no.']);
  const cDocs = findCol(['nexus docs upload']);
  const cFtyRem = findCol(['fty remark', 'factory remark']);
  const cPo = findCol(['po number']);
  const cFpo = findCol(['factory po number', 'wsv po number', 'fty po#']);
  const cItem = findCol(['buyer item number']);
  const cColor = findCol(['color description']);
  const cDest = findCol(['destination country']);
  const cWh = findCol(['warehouse code']);
  const cStyle = findCol(['style description']);
  const cGender = findCol(['gender']);
  const cOrderType = findCol(['order type']);
  const cShipMethod = findCol(['shipment method']);
  const cEquip = findCol(['equip type', 'equipment type']);
  const cFtyEquip = findCol(['fty equipment remark']);
  const cNewSwed = findCol(['new swed (exgo)', 'new swed']);
  const cLateVb = findCol(['late vb reason']);
  const cQty = findCol(['quantity (prs)', 'prs']);
  const cCtns = findCol(['ctns']);
  const cNw = findCol(['n.w (kgs)', 'n.w']);
  const cGw = findCol(['g.w (kgs)', 'g.w']);
  const cCbm = findCol(['cbm']);
  const cRtd = findCol(['requested ready date (rtd)', 'rtd']);
  const cSwed = findCol(['ship window end date', 'swed']);
  const cEstCrd = findCol(['est cargo ready date in vb']);
  const cActShip = findCol(['actual ship date']);
  const cPrice = findCol(['unit price (usd)', 'unit price']);
  const cExtra = findCol(['extra cost (usd)', 'extra cost']);
  const cHts = findCol(['hts code']);
  const cPoCat = findCol(['po category']);
  const cSeason = findCol(['season']);
  const cVendor = findCol(['vendor name']);
  const cBuyer = findCol(['buyer name']);
  const cFinalNxs = findCol(['final destination_nxs']);
  const cVessel = findCol(['vessel or flight no.']);
  const cEtd = findCol(['vessel or flight etd', 'etd']);
  const cAtd = findCol(['vessel or flight atd', 'atd']);
  const cCont = findCol(['Cont/Truck no.']);
  const cSeal = findCol(['seal no.']);
  const cPod = findCol(['place of delivery']);
  const cFinalDest = findCol(['final destination']);
  const cSiVgm = findCol(['si/vgm cut-off date/time']);
  const cCfsPlace = findCol(['place of cfs/cy drop off']);
  const cCfsCut = findCol(['cfs/cy cut-off date/time']);
  const cExitFty = findCol(['exit factory date/time']);
  const cFiSched = findCol(['fi/di schedule']);
  const cActFi = findCol(['actual fi date']);
  const cInspStat = findCol(['inspection status']);
  const cMicroPak = findCol(['no. of micro pak (strip)', 'micro pak']);

  const g = (row: unknown[], col: number) => (col >= 0 ? row[col] : null);
  const out: LoadPlanRow[] = [];

  for (let r = headerIdx + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const fpo = toStr(g(row, cFpo));
    const equipRaw = toStr(g(row, cEquip));
    if (!fpo) continue;
    if (equipRaw && equipRaw.toLowerCase().startsWith('total ')) continue;

    const swed = toDateStr(g(row, cSwed));
    const ptsNo = toStr(g(row, cPts));
    const deadline = calcDeadlineBooking(swed);
    const qty = toNum(g(row, cQty)) ?? 0;
    const price = toNum(g(row, cPrice)) ?? 0;
    const extra = toNum(g(row, cExtra)) ?? 0;
    const fob = Math.round(qty * price * 100) / 100;
    const nxsAmt = Math.round((fob + extra) * 100) / 100;

    out.push({
      swed_month: calcSwedMonth(swed),
      invoice_no: toStr(g(row, cInv)),
      invoice_date: toDateStr(g(row, cInvDate)),
      nexus_invoice_status: toStr(g(row, cNexInvStat)),
      pp_number: toStr(g(row, cPp)),
      document_folder_no: toStr(g(row, cSscc)),
      deadline_booking: deadline,
      vb_status_warning: calcVbWarning(deadline, ptsNo),
      vendor_booking_no: ptsNo,
      pts_status: toStr(g(row, cPtsStat)),
      pts_created_date: toDateStr(g(row, cPtsDate)),
      nexus_booking_tp: toStr(g(row, cTp)),
      forwarder_name: toStr(g(row, cLsp)),
      forwarder_booking_no: toStr(g(row, cFwdBk)),
      fwd_booking_received_date: toDateStr(g(row, cFwdBkDate)),
      forwarder_bl_no: toStr(g(row, cBl)),
      cutoff_time: toDateTimeStr(g(row, cCutoff)) ?? toDateTimeStr(g(row, cCfsCut)),
      shipment_status: toStr(g(row, cShipStat)),
      nexus_pl_no: toStr(g(row, cNexPl)),
      nexus_docs_upload: toStr(g(row, cDocs)),
      fty_remark: toStr(g(row, cFtyRem)),
      po_number: toStr(g(row, cPo)),
      factory_po_number: fpo,
      buyer_item_number: toStr(g(row, cItem)),
      color_description: toStr(g(row, cColor)),
      destination_country: toStr(g(row, cDest)),
      warehouse_code: toStr(g(row, cWh)),
      style_description: toStr(g(row, cStyle)),
      gender: toStr(g(row, cGender)),
      order_type: toStr(g(row, cOrderType)),
      shipment_method: toStr(g(row, cShipMethod)),
      equip_type: equipRaw,
      fty_equip_remark: toStr(g(row, cFtyEquip)),
      new_swed: toDateStr(g(row, cNewSwed)),
      late_vb_reason: toStr(g(row, cLateVb)),
      quantity_prs: qty,
      ctns: toNum(g(row, cCtns)),
      nw_kgs: roundTo(toNum(g(row, cNw)), 2),
      gw_kgs: roundTo(toNum(g(row, cGw)), 2),
      cbm: roundTo(toNum(g(row, cCbm)), 3),
      rtd: toDateStr(g(row, cRtd)),
      swed,
      est_crd_in_vb: toDateStr(g(row, cEstCrd)),
      actual_ship_date: toDateStr(g(row, cActShip)),
      unit_price_usd: price,
      total_fob_amount: fob,
      extra_cost_usd: extra,
      nexus_invoice_amount: nxsAmt,
      hts_code: toStr(g(row, cHts)),
      po_category: toStr(g(row, cPoCat)),
      season: toStr(g(row, cSeason)),
      vendor_name: toStr(g(row, cVendor)) ?? 'WSV',
      buyer_name: toStr(g(row, cBuyer)),
      final_destination_nxs: toStr(g(row, cFinalNxs)),
      vessel_flight_no: toStr(g(row, cVessel)),
      vessel_flight_etd: toDateStr(g(row, cEtd)),
      vessel_atd: toDateStr(g(row, cAtd)),
      container_no: toStr(g(row, cCont)),
      seal_no: toStr(g(row, cSeal)),
      place_of_delivery: toStr(g(row, cPod)),
      final_destination: toStr(g(row, cFinalDest)),
      si_vgm_cutoff: toDateTimeStr(g(row, cSiVgm)),
      place_of_cfs_cy: toStr(g(row, cCfsPlace)),
      cfs_cy_cutoff: toDateTimeStr(g(row, cCfsCut)) ?? toDateTimeStr(g(row, cCutoff)),
      exit_factory_datetime: toDateTimeStr(g(row, cExitFty)),
      fi_di_schedule: toDateStr(g(row, cFiSched)),
      actual_fi_date: toDateStr(g(row, cActFi)),
      inspection_status: toStr(g(row, cInspStat)),
      no_of_micro_pak: toNum(g(row, cMicroPak)),
    });
  }

  return { rows: out, schemaCheck, sheetName, importedHeaders };
}

export async function parseFinalLoadPlan(file: File): Promise<LoadPlanRow[]> {
  const res = await parseFinalLoadPlanWithSchema(file, null);
  return res.rows;
}

const todayTag = () => new Date().toISOString().slice(0, 10);

async function triggerExcelDownload(wb: ExcelJS.Workbook, filename: string) {
  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

const thinBorder: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
};

const mediumTopBottomBorder: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FF0F172A' } },
  bottom: { style: 'double', color: { argb: 'FF0F172A' } },
  left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
};

/**
 * Helper tính chiều rộng cột theo đúng công thức: data dài nhất + 15.
 * Header dài sẽ tự xuống dòng (wrapText) và căn giữa ô.
 */
function applyDataDrivenColumnWidths(
  ws: ExcelJS.Worksheet,
  headerRowIndex: number,
  firstDataRow: number,
  lastDataRow: number,
  lastColIndex: number,
  padding = 4,
  startColIndex = 1
) {
  for (let c = startColIndex; c <= lastColIndex; c++) {
    // Đảm bảo header luôn xuống dòng và căn giữa
    const hCell = ws.getRow(headerRowIndex).getCell(c);
    hCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    let maxDataLen = 0;
    for (let r = firstDataRow; r <= lastDataRow; r++) {
      const val = ws.getRow(r).getCell(c).value;
      const text =
        val && typeof val === 'object' && 'result' in val
          ? String((val as { result?: unknown }).result ?? '')
          : val === null || val === undefined
          ? ''
          : String(val);
      if (text.length > maxDataLen) maxDataLen = text.length;
    }
    ws.getColumn(c).width = maxDataLen + padding;
  }
}

/**
 * Helper áp dụng format chuẩn Xanh Navy cho Shipment Report & Shipment Schedule
 * (KHÔNG dùng cho exportWeeklyLoadingPlan vì Weekly là template cố định của khách hàng)
 */
function applyNavyReportStyle(
  ws: ExcelJS.Worksheet,
  options: {
    titleEn: string;
    titleVi: string;
    titleStartRow: number;
    headerRowIndex: number;
    firstDataRow: number;
    lastDataRow: number;
    totalRowIndex?: number;
    lastColIndex: number;
    statusColIndex?: number;
    qtyColIndexes?: number[];
    dateColIndexes?: number[];
  }
) {
  const {
    titleEn,
    titleVi,
    titleStartRow,
    headerRowIndex,
    firstDataRow,
    lastDataRow,
    totalRowIndex,
    lastColIndex,
    statusColIndex,
    qtyColIndexes = [],
    dateColIndexes = [],
  } = options;

  const NAVY = 'FF1E3A5F';
  const ZEBRA = 'FFF8FAFC';
  const BORDER_GRAY = 'FFD1D5DB';
  const TOTAL_BG = 'FFE2E8F0';
  const SHIPPED_BG = 'FFDCFCE7';
  const SHIPPED_TEXT = 'FF166534';
  const TEXT_DARK = 'FF1F2937';
  const TEXT_MUTED = 'FF4B5563';

  // 1. Tắt gridlines mặc định của Excel và cố định dòng tiêu đề
  ws.views = [{ showGridLines: false, state: 'frozen', ySplit: headerRowIndex }];

  // 2. Gộp ô tiêu đề chính & phụ đề tiếng Việt
  try {
    ws.unMergeCells(titleStartRow, 1, titleStartRow, lastColIndex);
  } catch { /* ignore */ }
  try {
    ws.unMergeCells(titleStartRow + 1, 1, titleStartRow + 1, lastColIndex);
  } catch { /* ignore */ }

  ws.mergeCells(titleStartRow, 1, titleStartRow, lastColIndex);
  const tEn = ws.getCell(titleStartRow, 1);
  tEn.value = titleEn;
  tEn.font = { name: 'Arial', size: 16, bold: true, color: { argb: NAVY } };
  tEn.alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getRow(titleStartRow).height = 26;

  ws.mergeCells(titleStartRow + 1, 1, titleStartRow + 1, lastColIndex);
  const tVi = ws.getCell(titleStartRow + 1, 1);
  tVi.value = titleVi;
  tVi.font = { name: 'Arial', size: 10.5, italic: true, color: { argb: TEXT_MUTED } };
  tVi.alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getRow(titleStartRow + 1).height = 18;

  // 3. Dòng tiêu đề cột (nền Xanh Navy, chữ trắng, wrap text, căn giữa)
  const hRow = ws.getRow(headerRowIndex);
  hRow.height = 34;
  for (let c = 1; c <= lastColIndex; c++) {
    const cell = hRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
    cell.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = {
      top: { style: 'thin', color: { argb: NAVY } },
      bottom: { style: 'medium', color: { argb: NAVY } },
      left: { style: 'thin', color: { argb: 'FF335C81' } },
      right: { style: 'thin', color: { argb: 'FF335C81' } },
    };
  }

  // 4. Vùng dữ liệu (zebra striping, viền xám nhạt, căn lề chuẩn)
  for (let r = firstDataRow; r <= lastDataRow; r++) {
    const row = ws.getRow(r);
    row.height = 20;
    const isZebra = (r - firstDataRow) % 2 === 1;

    for (let c = 1; c <= lastColIndex; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Arial', size: 9.5, color: { argb: TEXT_DARK } };
      if (isZebra) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      }
      cell.border = {
        top: { style: 'thin', color: { argb: BORDER_GRAY } },
        bottom: { style: 'thin', color: { argb: BORDER_GRAY } },
        left: { style: 'thin', color: { argb: BORDER_GRAY } },
        right: { style: 'thin', color: { argb: BORDER_GRAY } },
      };

      if (qtyColIndexes.includes(c)) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (dateColIndexes.includes(c)) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (c === statusColIndex) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        const statusText = String(cell.value ?? '').trim().toUpperCase();
        if (statusText === 'SHIPPED') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: SHIPPED_BG } };
          cell.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: SHIPPED_TEXT } };
        }
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    }
  }

  // 5. Dòng TOTAL (nền xám xanh nhạt, viền dưới nét đôi kiểu kế toán)
  if (totalRowIndex && totalRowIndex >= lastDataRow) {
    const tRow = ws.getRow(totalRowIndex);
    tRow.height = 24;
    for (let c = 1; c <= lastColIndex; c++) {
      const cell = tRow.getCell(c);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: TOTAL_BG } };
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: NAVY } };
      cell.border = {
        top: { style: 'thin', color: { argb: NAVY } },
        bottom: { style: 'double', color: { argb: NAVY } },
        left: { style: 'thin', color: { argb: BORDER_GRAY } },
        right: { style: 'thin', color: { argb: BORDER_GRAY } },
      };
      if (qtyColIndexes.includes(c)) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    }
  }

  // 6. Chiều rộng cột = data dài nhất + 15, header dài tự xuống dòng căn giữa
  applyDataDrivenColumnWidths(
    ws,
    headerRowIndex,
    firstDataRow,
    totalRowIndex ?? lastDataRow,
    lastColIndex, 4);

  // 7. Thiết lập trang in A4 ngang vừa 1 trang rộng
  ws.pageSetup = {
    orientation: 'landscape',
    paperSize: 9, // A4
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
  };
}

/**
 * PHỤ 1: Xuất Final Load Plan (.xlsx) 69 cột A -> BQ, giữ định dạng template & dòng Total <Equip type>
 */
export async function exportFinalLoadPlan(rows: LoadPlanRow[]) {
  const headers = [
    'SWED month', 'Invoice number', 'Invoice date', 'Nexus Invoice status', 'Packing Plan Number (PP#)',
    'SSCC scanning', 'Deadline booking', 'VB status warning', 'Vendor Booking No. (PTS#)', 'PTS status',
    'PTS Created date', 'Nexus booking (TP#)', 'Forwarder name (LSP)', 'Forwarder booking#', 'FWD booking received date',
    'Forwarder B/L#', "Cut off time (LSP's booking)", 'Shipment status', 'Nexus packing list no.', 'Nexus docs upload',
    'FTY remark', 'PO Number', 'Factory PO Number', 'Buyer Item Number', 'Color Description',
    'Destination Country', 'Warehouse Code', 'Style Description', 'Gender', 'Order Type',
    'Shipment method', 'Equip type', 'FTY Equipment remark', 'New SWED (Exgo)', 'Late VB Reason',
    'Quantity (prs)', 'CTNS', 'N.W (kgs)', 'G.W (kgs)', 'CBM',
    'Requested ready date (RTD)', 'Ship Window End Date', 'Est Cargo Ready date in VB', 'Actual Ship Date',
    'Unit price (usd)', 'Total FOB amount', 'Extra cost (usd)', 'Nexus invoice amount (usd)', 'HTS Code',
    'PO Category', 'Season', 'Vendor name', 'Buyer Name', 'Final Destination_Nxs',
    'Vessel or Flight no.', 'Vessel or Flight ETD', 'Vessel or Flight ATD (Departed)', 'Cont/Truck no.', 'Seal No.',
    'Place of Delivery', 'Final Destination', 'SI/VGM cut-off date/time', ' Place of CFS/CY drop off', 'CFS/CY Cut-off date/time',
    'Exit Factory date/time', 'FI/DI schedule', 'Actual FI Date', 'Inspection Status', 'No. of Micro pak (strip)',
  ];

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Final Load Plan', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  const hRow = ws.addRow(headers);
  hRow.height = 32;
  hRow.eachCell((cell) => {
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = thinBorder;
  });

  const groups = new Map<string, LoadPlanRow[]>();
  for (const r of rows) {
    const key = `${r.invoice_no ?? ''}||${r.equip_type ?? ''}`;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key)!.push(r);
  }

  for (const grp of groups.values()) {
    let sumQty = 0, sumCtns = 0, sumNw = 0, sumGw = 0, sumCbm = 0, sumFob = 0;
    for (const r of grp) {
      sumQty += r.quantity_prs ?? 0;
      sumCtns += r.ctns ?? 0;
      sumNw += r.nw_kgs ?? 0;
      sumGw += r.gw_kgs ?? 0;
      sumCbm += r.cbm ?? 0;
      sumFob += r.total_fob_amount ?? 0;

      const dRow = ws.addRow([
        r.swed_month ?? '', r.invoice_no ?? '', formatDateDisplay(r.invoice_date), r.nexus_invoice_status ?? '', r.pp_number ?? '',
        r.document_folder_no ?? '', formatDateDisplay(r.deadline_booking), r.vb_status_warning ?? '', r.vendor_booking_no ?? '', r.pts_status ?? '',
        formatDateDisplay(r.pts_created_date), r.nexus_booking_tp ?? '', r.forwarder_name ?? '', r.forwarder_booking_no ?? '', formatDateDisplay(r.fwd_booking_received_date),
        r.forwarder_bl_no ?? '', formatDateTimeDisplay(r.cutoff_time), r.shipment_status ?? '', r.nexus_pl_no ?? '', r.nexus_docs_upload ?? '',
        r.fty_remark ?? '', r.po_number ?? '', r.factory_po_number, r.buyer_item_number ?? '', r.color_description ?? '',
        r.destination_country ?? '', r.warehouse_code ?? '', r.style_description ?? '', r.gender ?? '', r.order_type ?? '',
        r.shipment_method ?? '', r.equip_type ?? '', r.fty_equip_remark ?? '', formatDateDisplay(r.new_swed), r.late_vb_reason ?? '',
        r.quantity_prs, r.ctns ?? '', r.nw_kgs !== null ? Number(r.nw_kgs.toFixed(2)) : '', r.gw_kgs !== null ? Number(r.gw_kgs.toFixed(2)) : '', r.cbm !== null ? Number(r.cbm.toFixed(3)) : '',
        formatDateDisplay(r.rtd), formatDateDisplay(r.swed), formatDateDisplay(r.est_crd_in_vb), formatDateDisplay(r.actual_ship_date),
        r.unit_price_usd, Number(r.total_fob_amount.toFixed(2)), Number(r.extra_cost_usd.toFixed(2)), Number(r.nexus_invoice_amount.toFixed(2)), r.hts_code ?? '',
        r.po_category ?? '', r.season ?? '', r.vendor_name ?? 'WSV', r.buyer_name ?? '', r.final_destination_nxs ?? '',
        r.vessel_flight_no ?? '', formatDateDisplay(r.vessel_flight_etd), formatDateDisplay(r.vessel_atd), r.container_no ?? '', r.seal_no ?? '',
        r.place_of_delivery ?? '', r.final_destination ?? '', formatDateTimeDisplay(r.si_vgm_cutoff), r.place_of_cfs_cy ?? '', formatDateTimeDisplay(r.cfs_cy_cutoff),
        formatDateTimeDisplay(r.exit_factory_datetime), formatDateDisplay(r.fi_di_schedule), formatDateDisplay(r.actual_fi_date), r.inspection_status ?? '', r.no_of_micro_pak ?? '',
      ]);
      dRow.height = 19;
      dRow.eachCell((cell, colNumber) => {
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
        cell.border = thinBorder;
        const isNum = [36, 37, 38, 39, 40, 45, 46, 47, 48, 69].includes(colNumber);
        cell.alignment = { horizontal: isNum ? 'right' : 'center', vertical: 'middle' };
        if ([38, 39, 45, 46, 47, 48].includes(colNumber) && typeof cell.value === 'number') {
          cell.numFmt = '#,##0.00';
        } else if (colNumber === 40 && typeof cell.value === 'number') {
          cell.numFmt = '#,##0.000';
        } else if ([36, 37, 69].includes(colNumber) && typeof cell.value === 'number') {
          cell.numFmt = '#,##0';
        }
      });
    }

    const subArr = new Array(headers.length).fill('');
    const equip = grp[0]?.equip_type ?? '';
    subArr[17] = grp[0]?.shipment_status ?? '';
    subArr[31] = equip ? `Total ${equip}` : 'Total';
    subArr[35] = sumQty;
    subArr[36] = sumCtns;
    subArr[37] = Number(sumNw.toFixed(2));
    subArr[38] = Number(sumGw.toFixed(2));
    subArr[39] = Number(sumCbm.toFixed(3));
    subArr[45] = Number(sumFob.toFixed(2));
    const subRow = ws.addRow(subArr);
    subRow.height = 20;
    subRow.eachCell((cell, colNumber) => {
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
      cell.border = mediumTopBottomBorder;
      const isNum = [36, 37, 38, 39, 40, 46].includes(colNumber);
      cell.alignment = { horizontal: isNum ? 'right' : 'center', vertical: 'middle' };
      if ([38, 39, 46].includes(colNumber) && typeof cell.value === 'number') {
        cell.numFmt = '#,##0.00';
      } else if (colNumber === 40 && typeof cell.value === 'number') {
        cell.numFmt = '#,##0.000';
      } else if ([36, 37].includes(colNumber) && typeof cell.value === 'number') {
        cell.numFmt = '#,##0';
      }
    });
  }

  applyDataDrivenColumnWidths(ws, 1, 2, ws.rowCount, headers.length, 4);

  await triggerExcelDownload(wb, `Final_Load_Plan_${todayTag()}.xlsx`);
}

/**
 * PHỤ 2: Xuất 01.Shipment report.xlsx (Sheet 'Report', 15 cột A -> O, format Xanh Navy chuẩn)
 */
function calcArialVisualWidth(str: string): number {
  let w = 0;
  for (const ch of str) {
    if (' iljt.,:;/|-()'.includes(ch)) w += 0.6;
    else if (ch === ' ') w += 0.45;
    else if ('WM'.includes(ch)) w += 1.45;
    else if (ch >= 'A' && ch <= 'Z') w += 1.2;
    else if (ch >= '0' && ch <= '9') w += 0.95;
    else w += 1.0;
  }
  return w;
}

function applyCustomColumnWidths(
  ws: ExcelJS.Worksheet,
  headerRowIndex: number,
  firstDataRow: number,
  lastDataRow: number,
  lastColIndex: number
) {
  const headerRow = ws.getRow(headerRowIndex);
  for (let c = 1; c <= lastColIndex; c++) {
    // Header dai tu xuong dong va can giua
    const hCell = headerRow.getCell(c);
    const currAlign = hCell.alignment ?? {};
    hCell.alignment = {
      ...currAlign,
      horizontal: 'center',
      vertical: 'middle',
      wrapText: true,
    };

    // Chi tinh do rong hien thi thuc te cua data (khong tinh header)
    let maxW = 0;
    for (let r = firstDataRow; r <= lastDataRow; r++) {
      const val = ws.getRow(r).getCell(c).value;
      if (val === null || val === undefined) continue;
      let str = '';
      if (typeof val === 'object' && 'result' in val && val.result !== undefined) {
        str = String(val.result);
      } else if (typeof val === 'object' && 'richText' in val && Array.isArray(val.richText)) {
        str = val.richText.map((t) => t.text).join('');
      } else {
        str = String(val);
      }
      const vw = calcArialVisualWidth(str);
      if (vw > maxW) maxW = vw;
    }

    const col = ws.getColumn(c);
    if (!col.hidden) {
      col.width = Math.max(7, Math.ceil(maxW) + 2);
    }
  }
}

async function highlightChangesAndSaveSnapshot(
  ws: ExcelJS.Worksheet,
  storageKey: string,
  rowKeys: string[],
  firstDataRow: number,
  lastColIndex: number,
  targetCols?: number[]
) {
  let prev: Record<string, string[]> | null = null;
  try {
    const { data, error } = await supabase
      .from('report_snapshots')
      .select('snapshot')
      .eq('report_key', storageKey)
      .maybeSingle();
    if (!error && data?.snapshot && typeof data.snapshot === 'object') {
      prev = data.snapshot as Record<string, string[]>;
    }
  } catch {
    prev = null;
  }

  const next: Record<string, string[]> = {};
  const highlightFill: ExcelJS.Fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFEF08A' },
  };
  const whiteFill: ExcelJS.Fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFFFFFF' },
  };

  rowKeys.forEach((key, idx) => {
    const excelRow = ws.getRow(firstDataRow + idx);
    const values: string[] = [];
    for (let c = 1; c <= lastColIndex; c++) {
      const v = excelRow.getCell(c).value;
      const str = v === null || v === undefined ? '' : String(v).trim();
      values.push(str);
    }
    next[key] = values;

    for (let c = 1; c <= lastColIndex; c++) {
      if (targetCols && !targetCols.includes(c)) continue;
      const cell = excelRow.getCell(c);
      if (!prev) {
        cell.fill = whiteFill;
        continue;
      }
      const prevVals = prev[key];
      const currStr = values[c - 1];
      if (!prevVals) {
        cell.fill = currStr !== '' ? highlightFill : whiteFill;
      } else {
        const oldStr = prevVals[c - 1] ?? '';
        cell.fill = currStr !== oldStr && currStr !== '' ? highlightFill : whiteFill;
      }
    }
  });

  try {
    await supabase
      .from('report_snapshots')
      .upsert(
        {
          report_key: storageKey,
          snapshot: next,
          updated_at: new Date().toISOString(),
        },
        { onConflict: 'report_key' }
      );
  } catch {
    // Bo qua neu loi mang tam thoi
  }
}
export async function exportShipmentReport(rows: LoadPlanRow[]) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Report', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 8, activeCell: 'A7' }],
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });

  const r1 = ws.addRow(['WHISTLING SCIF (VIETNAM) CO.,LTD']);
  r1.getCell(1).font = { name: 'Arial', size: 13, bold: true, color: { argb: 'FF1E3A5F' } };
  r1.height = 22;

  const r2 = ws.addRow(['Lot B-5B5-CN, My Phuoc 3 Industrial Park, Thoi Hoa ward, Ho Chi Minh City, Vietnam']);
  r2.getCell(1).font = { name: 'Arial', size: 9.5, color: { argb: 'FF4B5563' } };
  r2.height = 18;

  const r3 = ws.addRow(['Customer:', 'ON AG']);
  r3.getCell(1).font = { name: 'Arial', size: 9.5, color: { argb: 'FF4B5563' } };
  r3.getCell(2).font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF1F2937' } };
  r3.height = 18;

  ws.addRow([]); // dòng 4
  ws.addRow([]); // dòng 5 (titleEn)
  ws.addRow([]); // dòng 6 (titleVi)

  const toExcelDate = (raw: string | Date | null | undefined): Date | '' => {
    if (!raw) return '';
    if (raw instanceof Date) return Number.isNaN(raw.getTime()) ? '' : raw;
    const s = String(raw).trim();
    if (!s) return '';
    // Bắt định dạng yyyy-mm-dd (kể cả có giờ phía sau)
    const mIso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (mIso) {
      return new Date(Date.UTC(Number(mIso[1]), Number(mIso[2]) - 1, Number(mIso[3])));
    }
    const d = new Date(s);
    if (Number.isNaN(d.getTime())) return '';
    return new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  };
  const r7 = ws.addRow(['Last updated:', toExcelDate(todayTag())]);
  r7.getCell(2).numFmt = 'dd-mmm-yyyy';
  r7.getCell(1).font = { name: 'Arial', size: 9.5, italic: true, color: { argb: 'FF4B5563' } };
  r7.getCell(2).font = { name: 'Arial', size: 9.5, bold: true, italic: true, color: { argb: 'FF1F2937' } };
  r7.height = 18;

  const headers = [
    'Ex/Ft date', 'Onboard date', 'Invoice Number', 'PO Number', 'WSV PO Number',
    'Buyer Item Number', 'Color Description', 'Destination Country', 'Warehouse Code', 'Shipment Method',
    'Style Description', 'Gender', 'Order type', 'PO Category', 'Quantity (prs)', 'CTNS', 'Shipment status',
  ];
  ws.addRow(headers); // dòng 8

  // Tải phiếu Delivery Note ASP + Shipping Summary để bổ sung cả đơn KHÔNG có trong Load Plan
  const aspDnByPo = new Map<string, Array<{ dnNo: string; dnDate: string; invNo?: string; qty: number; ctns?: number; customer?: string; }>>();
  const ssByPo = new Map<string, Record<string, unknown>>();
  try {
    const [{ data: dnRows }, { data: dnItems }, { data: ssRows }] = await Promise.all([
      supabase.from('delivery_notes').select('*'),
      supabase.from('delivery_note_items').select('*'),
      supabase.from('shipping_summary').select('*'),
    ]);

    for (const ss of ssRows || []) {
      const fpo = String(ss.factory_po_number || ss.factory_po || ss.fpo || '').trim().toLowerCase();
      if (fpo) ssByPo.set(fpo, ss as Record<string, unknown>);
    }

    const dnMap = new Map<string, { dnNo: string; dnDate: string; invNo: string; customer: string }>();
    for (const dn of dnRows || []) {
      const status = String(dn.status || '').trim().toLowerCase();
      if (status === 'cancelled' || status === 'draft') continue;
      const dnNo = String(dn.dn_number || dn.dn_no || '');
      if (dnNo.startsWith('DRAFT-')) continue;
      const cust = String(dn.customer || '').trim().toUpperCase();
      if (!cust || cust === 'ON') continue;
      dnMap.set(String(dn.id), {
        dnNo,
        dnDate: String(dn.delivery_date || dn.dn_date || ''),
        invNo: String(dn.invoice_no || dn.invoice_no || '').trim(),
        customer: cust,
      });
    }

    for (const item of dnItems || []) {
      const dnId = String(item.dn_id ?? item.delivery_note_id ?? '');
      const info = dnMap.get(dnId);
      if (!info) continue;
      const fpo = String(item.factory_po_number || item.factory_po || item.fpo || '').trim().toLowerCase();
      const q = Number(item.quantity_prs ?? item.qty ?? item.quantity_prs ?? item.pairs ?? 0);
      if (!fpo || q <= 0) continue;
      const list = aspDnByPo.get(fpo) || [];
      list.push({ dnNo: info.dnNo, dnDate: info.dnDate, invNo: info.invNo, qty: q, ctns: Number((item as any).ctns ?? (item as any).number_of_carton ?? (item as any).number_of_cartons ?? (item as any)["Number of carton"] ?? (item as any).cartons ?? (item as any).total_ctns ?? 0) || undefined, customer: String((info as any).customer || 'ASP').toUpperCase().trim() });
      aspDnByPo.set(fpo, list);
    }
  } catch {
    // Fallback nếu không tải được DN
  }

  const onRows: Array<LoadPlanRow> = [];
  const aspReportItems: Array<{
    exFtDate: string;
    onboardDate: string;
    invNo: string;
    poNo: string;
    fpo: string;
    buyerItem: string;
    color: string;
    country: string;
    whCode: string;
    method: string;
    style: string;
    gender: string;
    orderType: string;
    poCategory: string; qty: number;
    ctns?: number;
    status: string;
  }> = [];

  const handledPoKeys = new Set<string>();

  for (const r of rows) {
    const fpoKey = (r.factory_po_number || '').trim().toLowerCase();
    if (fpoKey) handledPoKeys.add(fpoKey);

    const dnBatches = aspDnByPo.get(fpoKey);
    if (dnBatches && dnBatches.length > 0) {
      const sorted = [...dnBatches].sort((a, b) => {
      const ta = toExcelDate(a.dnDate);
      const tb = toExcelDate(b.dnDate);
      const na = ta instanceof Date && !isNaN(ta.getTime()) ? ta.getTime() : (new Date(a.dnDate).getTime() || 0);
      const nb = tb instanceof Date && !isNaN(tb.getTime()) ? tb.getTime() : (new Date(b.dnDate).getTime() || 0);
      if (na !== nb) return na - nb;
      return String(a.invNo ?? '').localeCompare(String(b.invNo ?? ''));
    });
      const shippedSum = sorted.reduce((acc, b) => acc + b.qty, 0);
      const isPartial = (r.quantity_prs ?? 0) > 0 && shippedSum < (r.quantity_prs ?? 0);

      for (const batch of sorted) {
        aspReportItems.push({
          exFtDate: batch.dnDate || r.actual_ship_date || r.swed || '',
          onboardDate: batch.dnDate || r.vessel_atd || r.vessel_flight_etd || '',
          invNo: r.invoice_no || batch.invNo || '',
          poNo: r.po_number ?? '',
          fpo: r.factory_po_number,
          buyerItem: r.buyer_item_number ?? '',
          color: r.color_description ?? '',
          country: r.destination_country || 'VIETNAM',
          whCode: r.warehouse_code || 'WSV',
          method: r.shipment_method || 'ExW',
          style: r.style_description ?? '',
          gender: r.gender ?? '',
          orderType: (batch as any).customer || r.order_type || 'ASP',
          poCategory: String(r.po_category ?? (ssByPo.get(String(r.factory_po_number || '').trim().toLowerCase()) as any)?.po_category ?? (ssByPo.get(String(r.factory_po_number || '').trim().toLowerCase()) as any)?.['PO Category'] ?? '').trim(),
          qty: batch.qty,
          ctns: Number((batch as any).ctns || (r as any).ctns || (ssByPo.get(fpoKey) as any)?.ctns || 0) || undefined,
          status: isPartial ? 'PARTIAL' : 'SHIPPED',
        });
      }
      continue;
    }

    onRows.push(r);
  }

  // Bổ sung các PO ASP có phiếu DN thực xuất (Completed & Partial) nhưng KHÔNG nằm trong Load Plan
  for (const [fpoKey, dnBatches] of aspDnByPo.entries()) {
    if (handledPoKeys.has(fpoKey)) continue;
    const ss = ssByPo.get(fpoKey) || {};
    const orderQty = Number(ss.quantity_prs ?? 0);
    const sorted = [...dnBatches].sort((a, b) => {
      const ta = toExcelDate(a.dnDate);
      const tb = toExcelDate(b.dnDate);
      const na = ta instanceof Date && !isNaN(ta.getTime()) ? ta.getTime() : (new Date(a.dnDate).getTime() || 0);
      const nb = tb instanceof Date && !isNaN(tb.getTime()) ? tb.getTime() : (new Date(b.dnDate).getTime() || 0);
      if (na !== nb) return na - nb;
      return String(a.invNo ?? '').localeCompare(String(b.invNo ?? ''));
    });
    const shippedSum = sorted.reduce((acc, b) => acc + b.qty, 0);
    const isPartial = orderQty > 0 && shippedSum < orderQty;

    for (const batch of sorted) {
      aspReportItems.push({
        exFtDate: batch.dnDate,
        onboardDate: batch.dnDate,
        invNo: String(ss.invoice_no ?? '').trim() || batch.invNo || '',
        poNo: String(ss.po_number ?? ss.po_number ?? ''),
        fpo: String(ss.factory_po_number ?? fpoKey.toUpperCase()),
        buyerItem: String(ss.buyer_item_number ?? ss.buyer_item_number ?? ''),
        color: String(ss.color_description ?? ''),
        country: String(ss.destination_country ?? ss.country ?? 'VIETNAM') || 'VIETNAM',
        whCode: String(ss.warehouse_code ?? 'WSV') || 'WSV',
        method: String(ss.shipment_method ?? 'ExW') || 'ExW',
        style: String(ss.style_description ?? ''),
        gender: String(ss.gender ?? ''),
        orderType: (batch as any).customer || 'ASP',
        poCategory: String(ss.po_category ?? ss['PO Category'] ?? '').trim(),
        qty: batch.qty,
        status: isPartial ? 'PARTIAL' : 'SHIPPED',
      
          ctns: Number((batch as any).ctns || (ssByPo.get(fpoKey) as any)?.ctns || 0) || undefined,
        });
    }
  }

  // Helper tô màu dòng Total (chuẩn mẫu anh gửi)
  const styleSummaryRow = (row: ExcelJS.Row, bgArgb: string, fontArgb = 'FF0F172A') => {
    for (let col = 1; col <= 16; col++) {
      const cell = row.getCell(col);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: fontArgb } };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF94A3B8' } },
        bottom: { style: 'thin', color: { argb: 'FF94A3B8' } },
        left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      };
    }
    row.getCell(14).numFmt = '#,##0';
    row.height = 20;
  };

  // ── BẢNG 1: ON (Load Plan Shipped) ──
  const onStartRow = ws.rowCount + 1;
  let onTotalQty = 0;

  const toSortTime = (val: any): number => {
    const d = toExcelDate(val);
    if (d instanceof Date && !isNaN(d.getTime())) return d.getTime();
    const t = new Date(String(val ?? '')).getTime();
    return Number.isFinite(t) ? t : 0;
  };

  const getExFtDateStr = (row: any): string => {
    const raw = String(
      row.exit_factory_datetime ||
      row.actual_ex_fty_date ||
      row.ex_fty_date ||
      row.exit_factory_date ||
      row.actual_ship_date ||
      row.swed ||
      ''
    ).trim();
    return raw.split(/[ T]/)[0] || raw;
  };

  const sortedOnRows = [...onRows].sort((a: any, b: any) => {
    const diff = toSortTime(getExFtDateStr(a)) - toSortTime(getExFtDateStr(b));
    if (diff !== 0) return diff;
    const invCmp = String(a.invoice_no ?? '').localeCompare(String(b.invoice_no ?? ''));
    if (invCmp !== 0) return invCmp;
    return String(a.factory_po_number ?? '').localeCompare(String(b.factory_po_number ?? ''));
  });

  for (const r of sortedOnRows) {
    const rAny = r as unknown as Record<string, any>;
    const rawExitFty = String(
      r.exit_factory_datetime ||
      rAny.actual_ex_fty_date ||
      rAny.ex_fty_date ||
      rAny.exit_factory_date ||
      r.actual_ship_date ||
      r.swed ||
      ''
    ).trim();
    const exFtDate = rawExitFty.split(/[ T]/)[0] || rawExitFty;

    onTotalQty += r.quantity_prs ?? 0;
    const dRow = ws.addRow([
      toExcelDate(exFtDate),
      toExcelDate(r.vessel_atd || r.vessel_flight_etd),
      r.invoice_no ?? '',
      r.po_number ?? '',
      r.factory_po_number,
      r.buyer_item_number ?? '',
      r.color_description ?? '',
      r.destination_country ?? '',
      r.warehouse_code ?? '',
      r.shipment_method ?? '',
      r.style_description ?? '',
      r.gender ?? '',
      r.order_type ?? '',
      r.po_category ?? '',
      r.quantity_prs,
      Number((r as any).ctns ?? 0) || '',
      r.shipment_status ?? '',
    ]);
    dRow.getCell(1).numFmt = 'dd-mmm-yyyy';
    dRow.getCell(2).numFmt = 'dd-mmm-yyyy';
    dRow.getCell(15).numFmt = '#,##0';
    dRow.getCell(14).alignment = { vertical: 'middle', horizontal: 'center' };
    const onStCell = dRow.getCell(17);
    onStCell.alignment = { vertical: 'middle', horizontal: 'center' };
    const onStVal = String(dRow.getCell(17).value ?? '').toUpperCase();
    if (onStVal === 'SHIPPED') {
      onStCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
      onStCell.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF166534' } };
    } else if (onStVal === 'PARTIAL') {
      onStCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
      onStCell.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF92400E' } };
    }
  }
  const onEndRow = ws.rowCount;
  for (let rr = onStartRow; rr <= onEndRow; rr++) {
    const rObj = ws.getRow(rr);
    rObj.getCell(14).alignment = { vertical: 'middle', horizontal: 'center' };
    rObj.getCell(15).alignment = { vertical: 'middle', horizontal: 'right' };
    rObj.getCell(15).numFmt = '#,##0';
    rObj.getCell(16).alignment = { vertical: 'middle', horizontal: 'center' };
  }

  const onTotRow = ws.addRow([
    '', '', '', '', '', '', '', '', '', '', 'TOTAL ON', '', '', '',
    onRows.length > 0
      ? { formula: `SUBTOTAL(9,O${onStartRow}:O${onEndRow})`, result: onTotalQty }
      : 0,
    onRows.length > 0
      ? { formula: `SUBTOTAL(9,P${onStartRow}:P${onEndRow})` }
      : 0,
    '',
  ]);
  const onTotRowNum = onTotRow.number;
  styleSummaryRow(onTotRow, 'FFD9E1F2');

  // ── Helper render 1 khối khách hàng (ASP hoặc khách hàng động: PUMA, NIKE...) ──
  const renderDnGroup = (groupLabel: string, items: typeof aspReportItems) => {
    const startR = ws.rowCount + 1;
    let totalQ = 0;

    const sortedItems = [...items].sort((a, b) => {
      const diff = toSortTime(a.exFtDate) - toSortTime(b.exFtDate);
      if (diff !== 0) return diff;
      const invCmp = String(a.invNo ?? '').localeCompare(String(b.invNo ?? ''));
      if (invCmp !== 0) return invCmp;
      return String(a.fpo ?? '').localeCompare(String(b.fpo ?? ''));
    });

    for (const item of sortedItems) {
      totalQ += item.qty;
      const dRow = ws.addRow([
        toExcelDate(item.exFtDate),
        toExcelDate(item.onboardDate),
        item.invNo,
        item.poNo,
        item.fpo,
        item.buyerItem,
        item.color,
        item.country,
        item.whCode,
        item.method,
        item.style,
        item.gender,
        item.orderType,
        item.poCategory ?? '',
        item.qty,
        Number(item.ctns ?? 0) || '',
        item.status,
      ]);
      dRow.height = 19;
      for (let col = 1; col <= 16; col++) {
        const cell = dRow.getCell(col);
        cell.font = { name: 'Arial', size: 9.5, color: { argb: 'FF1F2937' } };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: (dRow.number % 2 === 0) ? 'FFF8FAFC' : 'FFFFFFFF' },
        };
        cell.border = {
          top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        };
        cell.alignment = {
          vertical: 'middle',
          horizontal:
            col === 1 || col === 2 || col === 12 || col === 13 || col === 14 || col === 16
              ? 'center'
              : col === 15
              ? 'right'
              : 'left',
        };
      }
      dRow.getCell(1).numFmt = 'dd-mmm-yyyy';
    dRow.getCell(2).numFmt = 'dd-mmm-yyyy';
    dRow.getCell(15).numFmt = '#,##0';
    dRow.getCell(14).alignment = { vertical: 'middle', horizontal: 'center' };
    const onStCell = dRow.getCell(17);
    onStCell.alignment = { vertical: 'middle', horizontal: 'center' };
    const onStVal = String(dRow.getCell(17).value ?? '').toUpperCase();
    if (onStVal === 'SHIPPED') {
      onStCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
      onStCell.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF166534' } };
    } else if (onStVal === 'PARTIAL') {
      onStCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
      onStCell.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF92400E' } };
    }
      const stCell = dRow.getCell(17);
      const stVal = String(item.status || '').toUpperCase();
      if (stVal === 'SHIPPED') {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
        stCell.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF166534' } };
      } else if (stVal === 'PARTIAL') {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
        stCell.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF92400E' } };
      }
    }
    const endR = ws.rowCount;
    const sumRow = ws.addRow([
      '', '', '', '', '', '', '', '', '', '', `TOTAL ${groupLabel}`, '', '', '',
      items.length > 0
        ? { formula: `SUBTOTAL(9,O${startR}:O${endR})`, result: totalQ }
        : 0,
      '',
    ]);
    styleSummaryRow(sumRow, 'FFD9E1F2');
    return { totalQ, sumRowNum: sumRow.number, endR };
  };

  // Nhóm ASP + các nhóm khách hàng động (PUMA, NIKE...)
  const aspOnlyItems = aspReportItems.filter((x) => String(x.orderType || 'ASP').toUpperCase() === 'ASP');
  const otherGroupsMap = new Map<string, typeof aspReportItems>();
  for (const item of aspReportItems) {
    const cust = String(item.orderType || 'ASP').toUpperCase().trim();
    if (cust === 'ASP') continue;
    const list = otherGroupsMap.get(cust) || [];
    list.push(item);
    otherGroupsMap.set(cust, list);
  }

  const totalRowNums: number[] = [onTotRowNum];
  let grandTotalQty = onTotalQty;

  const aspRes = renderDnGroup('ASP', aspOnlyItems);
  totalRowNums.push(aspRes.sumRowNum);
  grandTotalQty += aspRes.totalQ;
  let aspEndRow = aspRes.endR;

  for (const [custCode, custItems] of otherGroupsMap.entries()) {
    const cRes = renderDnGroup(custCode, custItems);
    totalRowNums.push(cRes.sumRowNum);
    grandTotalQty += cRes.totalQ;
    aspEndRow = cRes.endR;
  }

  // 1 dòng trống trước GRAND TOTAL
  ws.addRow([]);

  // ── DÒNG GRAND TOTAL (nền xanh dương đậm nổi bật) ──
  const grandFormula = totalRowNums.map((n) => `O${n}`).join('+');
  const totRow = ws.addRow([
    '', '', '', '', '', '', '', '', '', '', 'GRAND TOTAL', '', '', '',
    { formula: grandFormula, result: grandTotalQty },
    '',
  ]);
  styleSummaryRow(totRow, 'FF1E3A5F', 'FFFFFFFF');

  const startDataRow = onStartRow;
  const endDataRow = aspEndRow;

  applyNavyReportStyle(ws, {
    titleEn: 'SHIPMENT REPORT',
    titleVi: 'BÁO CÁO XUẤT HÀNG',
    titleStartRow: 5,
    headerRowIndex: 8,
    firstDataRow: startDataRow,
    lastDataRow: 8 + rows.length,
    totalRowIndex: 9 + rows.length,
    lastColIndex: 15,
    statusColIndex: 15,
    qtyColIndexes: [14],
    dateColIndexes: [1, 2, 12, 13],
  });

  applyCustomColumnWidths(ws, 8, startDataRow, 8 + rows.length, 16);

  // Chinh lai chieu rong PO Category (N) va Quantity (O) + bat wrapText header
  ws.getColumn(14).width = 10;
  ws.getColumn(15).width = 11;
  ws.getColumn(16).width = 10;
  ws.getColumn(17).width = 15;
  const hdrRow = ws.getRow(8);
  const srcHdrCell = hdrRow.getCell(15);
  const stHdrCell = hdrRow.getCell(16);
  if (srcHdrCell.fill) stHdrCell.fill = srcHdrCell.fill;
  if (srcHdrCell.font) stHdrCell.font = srcHdrCell.font;
  if (srcHdrCell.border) stHdrCell.border = srcHdrCell.border;
  stHdrCell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  hdrRow.getCell(14).alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  hdrRow.getCell(15).alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };

  // Ep width & can giua toan bo cot PO Category (N = 14) va Quantity (O = 15) tu header den cuoi bang
  ws.getColumn(14).width = 10;
  ws.getColumn(15).width = 11;
  for (let rr = 8; rr <= ws.rowCount; rr++) {
    const rowObj = ws.getRow(rr);
    rowObj.height = rr === 8 ? 28 : 19;
    rowObj.getCell(14).alignment = { vertical: 'middle', horizontal: 'center', wrapText: rr === 8 };
    rowObj.getCell(15).alignment = { vertical: 'middle', horizontal: 'center', wrapText: rr === 8 };

    // Can giua tat ca cac o cua dong TOTAL va GRAND TOTAL
    const labelVal = String(rowObj.getCell(11).value ?? '').toUpperCase();
    if (labelVal.includes('TOTAL')) {
      rowObj.getCell(16).numFmt = '#,##0';
      for (let cc = 1; cc <= 17; cc++) {
        rowObj.getCell(cc).alignment = { vertical: 'middle', horizontal: 'center' };
      }
    }
  }

  // Bật bộ lọc (AutoFilter) trên dòng header số 8 (A8 -> O...)
  ws.autoFilter = {
    from: { row: 8, column: 1 },
    to: { row: Math.max(8, ws.rowCount), column: 15 },
  };
  // Khóa độ rộng cột A & B cho vừa khít ngày dd-mmm-yyyy
  ws.getColumn(1).width = 14;
  ws.getColumn(2).width = 14;
  ws.getColumn(4).width = 19;
  ws.getColumn(14).width = Math.max(ws.getColumn(14).width ?? 0, 16);

  // Ep nen trang cho cot A (Ex/Ft date)
  for (let r = startDataRow; r <= 8 + rows.length; r++) {
    ws.getRow(r).getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
  }

  // Chi highlight cot E (WSV PO Number / Factory PO = 5) cho cac PO moi them so voi lan xuat truoc
  await highlightChangesAndSaveSnapshot(
    ws,
    'wsv_snapshot_shipment_report_v4',
    rows.map((r) => String(r.factory_po_number ?? '').trim() + '|' + String(r.po_number ?? '').trim()),
    startDataRow,
    15,
    [5]
  );

  // === SHEET 2: Delivery_History (chi loc ASP, dong bo style Shipment Report) ===
  const wsHist = wb.addWorksheet('Delivery_History', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 8, activeCell: 'A1' }],
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });

  // Dat mac dinh mo file tai sheet Delivery_History (index 1) o o A1
  wb.views = [{ x: 0, y: 0, width: 10000, height: 20000, firstSheet: 0, activeTab: 0, visibility: 'visible' }];

  const navyHex = 'FF1E3A5F';
  const borderThin = { style: 'thin' as const, color: { argb: 'FFCBD5E1' } };
  const borderAll = { top: borderThin, bottom: borderThin, left: borderThin, right: borderThin };

  // Header cong ty (dong bo 100% voi Sheet Report)
  wsHist.mergeCells('A1:N1');
  const hComp = wsHist.getCell('A1');
  hComp.value = 'WHISTLING SCIF (VIETNAM) CO.,LTD';
  hComp.font = { name: 'Arial', size: 11, bold: true, color: { argb: navyHex } };
  hComp.alignment = { horizontal: 'left', vertical: 'middle' };

  wsHist.mergeCells('A2:N2');
  const hAddr = wsHist.getCell('A2');
  hAddr.value = 'Lot B-5B5-CN, My Phuoc 3 Industrial Park, Thoi Hoa ward, Ho Chi Minh City, Vietnam';
  hAddr.font = { name: 'Arial', size: 9, color: { argb: 'FF475569' } };
  hAddr.alignment = { horizontal: 'left', vertical: 'middle' };

  wsHist.getCell('A3').value = 'Customer:';
  wsHist.getCell('A3').font = { name: 'Arial', size: 9, color: { argb: 'FF475569' } };
  wsHist.getCell('B3').value = 'ASP';
  wsHist.getCell('B3').font = { name: 'Arial', size: 9, bold: true, color: { argb: navyHex } };

  wsHist.mergeCells('A5:N5');
  const hTitle = wsHist.getCell('A5');
  hTitle.value = 'ASP DELIVERY HISTORY';
  hTitle.font = { name: 'Arial', size: 14, bold: true, color: { argb: navyHex } };
  hTitle.alignment = { horizontal: 'center', vertical: 'middle' };

  wsHist.mergeCells('A6:N6');
  const hSub = wsHist.getCell('A6');
  hSub.value = 'LỊCH SỬ GIAO HÀNG ASP (CHI TIẾT THEO ĐỢT / DN)';
  hSub.font = { name: 'Arial', size: 10, italic: true, color: { argb: 'FF64748B' } };
  hSub.alignment = { horizontal: 'center', vertical: 'middle' };

  wsHist.getCell('A7').value = 'Last updated:';
  wsHist.getCell('A7').font = { name: 'Arial', size: 9, italic: true, color: { argb: 'FF475569' } };
  wsHist.getCell('B7').value = new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }).replace(/ /g, '-');
  wsHist.getCell('B7').font = { name: 'Arial', size: 9, bold: true, italic: true, color: { argb: 'FF0F172A' } };

  wsHist.getRow(5).height = 24;
  wsHist.getRow(6).height = 18;
  wsHist.getRow(7).height = 18;

  // Header bang 14 cot (dong 8)
  const histHeaders = [
    'PO Category', 'Invoice No.', 'Factory PO', 'Customer PO',
    'Buyer Item', 'Color Description', 'Style Description', 'Gender',
    'Batch #', 'DN No.', 'Actual Ship Date', 'Shipped Qty (prs)',
    'CTNS', 'PO Status',
  ];
  const histHdrRow = wsHist.getRow(8);
  histHdrRow.height = 26;
  histHeaders.forEach((h, idx) => {
    const cell = histHdrRow.getCell(idx + 1);
    cell.value = h;
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: navyHex } };
    cell.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = borderAll;
  });

  // Tap hop du lieu chi rieng ASP tu aspDnByPo + ssByPo
  const pickVal = (obj: any, keys: string[]): string => {
    if (!obj) return '';
    for (const k of keys) {
      const v = obj[k];
      if (v !== undefined && v !== null && String(v).trim() !== '') return String(v).trim();
    }
    return '';
  };
  const pickNumVal = (obj: any, keys: string[]): number => {
    if (!obj) return 0;
    for (const k of keys) {
      const v = obj[k];
      if (v !== undefined && v !== null && v !== '') {
        const n = Number(String(v).replace(/,/g, ''));
        if (!Number.isNaN(n) && n !== 0) return n;
      }
    }
    return 0;
  };

  const todayIso = new Date().toISOString().slice(0, 10);
  const aspHistRows: Array<any[]> = [];

  for (const [fpoKey, dnBatches] of aspDnByPo.entries()) {
    const ss = (ssByPo.get(fpoKey) || {}) as Record<string, any>;
    const sortedBatches = [...dnBatches]
      .filter((b) => {
        const d = String(b.dnDate || '').slice(0, 10);
        return !d || d <= todayIso;
      })
      .sort((a, b) => String(a.dnDate || '').localeCompare(String(b.dnDate || '')));

    if (sortedBatches.length === 0) continue;

    // Chi lay ASP
    const cust = String((sortedBatches[0] as any).customer || ss.buyer_name || '').toUpperCase();
    const invCheck = String(sortedBatches[0].invNo || ss.invoice_number || '').toUpperCase();
    if (!cust.includes('ASP') && !invCheck.startsWith('ASP')) continue;

    const orderQty = pickNumVal(ss, ['qty', 'order_qty', 'quantity', 'total_qty', 'total_prs', 'ss_qty']);
    const shippedTotal = sortedBatches.reduce((s, b) => s + (Number(b.qty) || 0), 0);
    const poStatus =
      String(ss.old_swed || '').trim().toLowerCase() === 'shipped' || (orderQty > 0 && shippedTotal >= orderQty)
        ? 'Completed'
        : shippedTotal > 0
        ? 'Partial'
        : 'Not yet';

    sortedBatches.forEach((b, idx) => {
      aspHistRows.push([
        pickVal(ss, ['po_category', 'category']) || 'Bulk',
        String(b.invNo || pickVal(ss, ['invoice_number', 'invoice_no'])),
        pickVal(ss, ['factory_po_number', 'fpo']) || fpoKey,
        pickVal(ss, ['customer_po_number', 'po_number']),
        pickVal(ss, ['buyer_item_number', 'buyer_item']),
        pickVal(ss, ['color_description', 'Color Description', 'color', 'color_way']),
        pickVal(ss, ['style_description', 'Style Description', 'model', 'style_name']),
        pickVal(ss, ['gender']),
        idx + 1,
        String(b.dnNo || ''),
        String(b.dnDate || '').slice(0, 10),
        Number(b.qty) || 0,
        Number((b as any).ctns || (ss as any).ctns || 0) || '',
        poStatus,
      ]);
    });
  }

  // Sort theo Actual Ship Date tang dan -> DN No. -> Factory PO
  aspHistRows.sort((a, b) => {
    const d = String(a[10]).localeCompare(String(b[10]));
    if (d !== 0) return d;
    const dn = String(a[9]).localeCompare(String(b[9]));
    if (dn !== 0) return dn;
    return String(a[2]).localeCompare(String(b[2]));
  });

  let curHistRow = 9;
  aspHistRows.forEach((rData, rIdx) => {
    const row = wsHist.getRow(curHistRow);
    row.height = 20;
    const isAlt = rIdx % 2 === 1;
    rData.forEach((val, cIdx) => {
      const cell = row.getCell(cIdx + 1);
      cell.value = val;
      cell.font = { name: 'Arial', size: 9.5, color: { argb: 'FF1E293B' } };
      cell.border = borderAll;
      if (isAlt) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      }

      if (cIdx === 11 || cIdx === 12) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
        cell.numFmt = '#,##0';
      } else if (cIdx === 0 || cIdx === 7 || cIdx === 8 || cIdx === 10) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (cIdx === 13) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        if (val === 'Completed') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
          cell.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF166534' } };
        } else if (val === 'Partial') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFED7AA' } };
          cell.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FFC2410C' } };
        }
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    });
    curHistRow++;
  });

  // Dong TOTAL ASP dong
  if (aspHistRows.length > 0) {
    const lastDataRow = curHistRow - 1;
    const totalRow = wsHist.getRow(curHistRow);
    totalRow.height = 24;
    wsHist.mergeCells(`A${curHistRow}:K${curHistRow}`);
    for (let cIdx = 1; cIdx <= 14; cIdx++) {
      const cell = totalRow.getCell(cIdx);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: navyHex } };
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.border = borderAll;
    }
    const lblCell = totalRow.getCell(1);
    lblCell.value = 'TOTAL ASP';
    lblCell.alignment = { horizontal: 'center', vertical: 'middle' };

    const qtyTot = totalRow.getCell(12);
    qtyTot.value = { formula: `SUM(L9:L${lastDataRow})` };
    qtyTot.numFmt = '#,##0';
    qtyTot.alignment = { horizontal: 'right', vertical: 'middle' };

    const ctnTot = totalRow.getCell(13);
    ctnTot.value = { formula: `SUM(M9:M${lastDataRow})` };
    ctnTot.numFmt = '#,##0';
    ctnTot.alignment = { horizontal: 'right', vertical: 'middle' };

    wsHist.autoFilter = `A8:N${lastDataRow}`;
  }

  // Do rong 14 cot chuan
  [12, 14, 17, 19, 16, 22, 24, 10, 9, 16, 13, 15, 9, 13].forEach((w, i) => {
    wsHist.getColumn(i + 1).width = w;
  });

  
  // Dong bo style tieu de cot Q8 (Shipment status) va AutoFilter A8:Q
  const p8 = ws.getCell('P8');
  const q8 = ws.getCell('Q8');
  q8.fill = p8.fill;
  q8.font = p8.font;
  q8.border = p8.border;
  q8.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  ws.getColumn(16).width = 9;
  ws.getColumn(17).width = 14;
  ws.autoFilter = 'A8:Q8';

  
  /* fix-col-p-border */
  const thinB = { style: 'thin' as const, color: { argb: 'FFCBD5E1' } };
  for (let rr = 9; rr <= ws.rowCount; rr++) {
    const rObj = ws.getRow(rr);
    const oCell = rObj.getCell(15);
    const pCell = rObj.getCell(16);
    const hasRowData = oCell.value !== null && oCell.value !== undefined && oCell.value !== '';
    if (hasRowData) {
      pCell.border = oCell.border || { top: thinB, bottom: thinB, left: thinB, right: thinB };
      pCell.numFmt = '#,##0';
      pCell.alignment = { vertical: 'middle', horizontal: 'right' };
      if (!pCell.font) pCell.font = oCell.font;
    }
  }

  
  /* fix-subtotal-and-q-format */
  let lastGroupStart = 9;
  const thinBorder = { style: 'thin' as const, color: { argb: 'FFCBD5E1' } };
  const uniformThinBorder = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
  const totalFill = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FFD9E1F2' } };
  let lastDataRowOverall = 9;

  for (let rr = 9; rr <= ws.rowCount; rr++) {
    const rObj = ws.getRow(rr);
    const lbl = String(rObj.getCell(11).value ?? '').toUpperCase().trim();
    if (lbl.includes('GRAND TOTAL')) {
      rObj.getCell(15).value = { formula: `SUBTOTAL(9,O9:O${lastDataRowOverall})` };
      rObj.getCell(16).value = { formula: `SUBTOTAL(9,P9:P${lastDataRowOverall})` };
      rObj.getCell(15).numFmt = '#,##0';
      rObj.getCell(16).numFmt = '#,##0';
      rObj.getCell(15).alignment = { vertical: 'middle', horizontal: 'right' };
      rObj.getCell(16).alignment = { vertical: 'middle', horizontal: 'right' };

      const qCell = rObj.getCell(17);
      qCell.fill = rObj.getCell(15).fill;
      qCell.font = rObj.getCell(15).font;
      qCell.border = uniformThinBorder;
    } else if (lbl.includes('TOTAL')) {
      if (rr > lastGroupStart) {
        rObj.getCell(15).value = { formula: `SUBTOTAL(9,O${lastGroupStart}:O${rr - 1})` };
        rObj.getCell(16).value = { formula: `SUBTOTAL(9,P${lastGroupStart}:P${rr - 1})` };
        rObj.getCell(15).numFmt = '#,##0';
        rObj.getCell(16).numFmt = '#,##0';
      }
      // Dong bo mau nen xanh nhat (FFD9E1F2) + border 1 net mong (thin) tu cot A den cot Q
      for (let cc = 1; cc <= 17; cc++) {
        const cell = rObj.getCell(cc);
        cell.fill = totalFill;
        cell.border = uniformThinBorder;
      }
      rObj.getCell(15).alignment = { vertical: 'middle', horizontal: 'right' };
      rObj.getCell(16).alignment = { vertical: 'middle', horizontal: 'right' };
      lastGroupStart = rr + 1;
    } else {
      const oVal = rObj.getCell(15).value;
      if (oVal !== null && oVal !== undefined && oVal !== '') {
        lastDataRowOverall = rr;
        // Can phai thang hang toan bo du lieu cot O (Quantity) va cot P (CTNS)
        rObj.getCell(15).alignment = { vertical: 'middle', horizontal: 'right' };
        rObj.getCell(15).numFmt = '#,##0';
        rObj.getCell(16).alignment = { vertical: 'middle', horizontal: 'right' };
        rObj.getCell(16).numFmt = '#,##0';
      }
    }
  }

    /* fix-col-widths-and-grand-border */
  // Quy doi ExcelJS width ~ (px - 5) / 7
  ws.getColumn(5).width = 16.5;  // WSV PO Number (~120px)
  ws.getColumn(10).width = 12;   // Shipment Method (~88px)
  for (let rr = 9; rr <= ws.rowCount; rr++) {
    const smCell = ws.getRow(rr).getCell(10);
    smCell.alignment = { ...(smCell.alignment || {}), vertical: 'middle', wrapText: false };
  }
  ws.getColumn(6).width = 15.5;  // Buyer Item Number (~110px)
  ws.getColumn(14).width = 11;   // PO Category (~78px)

  const _d = new Date(); const _ymd = `${_d.getFullYear()}${String(_d.getMonth() + 1).padStart(2, "0")}${String(_d.getDate()).padStart(2, "0")}`; await triggerExcelDownload(wb, `${_ymd}_Shipment report.xlsx`);
}

/**
 * PHỤ 3: Xuất 02.Shipment schedule.xlsx (Sheet 'Schedule', giữ nguyên 33 cột A -> AG, format Xanh Navy chuẩn)
 */
export async function exportShipmentSchedule(rows: LoadPlanRow[]) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Schedule', {
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });

  const r1 = ws.addRow(['WHISTLING SCIF (VIETNAM) CO.,LTD']);
  r1.getCell(1).font = { name: 'Arial', size: 13, bold: true, color: { argb: 'FF1E3A5F' } };
  r1.height = 22;

  const r2 = ws.addRow(['Lot B-5B5-CN, My Phuoc 3 Industrial Park, Thoi Hoa ward, Ho Chi Minh City, Vietnam']);
  r2.getCell(1).font = { name: 'Arial', size: 9.5, color: { argb: 'FF4B5563' } };
  r2.height = 18;

  ws.addRow([]); // dòng 3 (titleEn)
  ws.addRow([]); // dòng 4 (titleVi)

  const r5 = ws.addRow(['Updated:', formatDateDisplay(todayTag())]);
  r5.getCell(1).font = { name: 'Arial', size: 9.5, italic: true, color: { argb: 'FF4B5563' } };
  r5.getCell(2).font = { name: 'Arial', size: 9.5, bold: true, italic: true, color: { argb: 'FF1F2937' } };
  r5.height = 18;

  const headers = [
    'SWED month', 'SI/VGM cut-off date/time', 'CFS/CY Cut-off date/time', 'Exit Factory date/time',
    'Invoice Number', 'Invoice date', 'Packing Plan Number (PP#)', 'Forwarder booking#', 'Shipment status',
    'PO Number', 'WSV PO Number', 'Buyer Item Number', 'Color Description', 'Destination Country',
    'Warehouse Code', 'Shipment Method', 'Style Description', 'Gender', 'Order Type', 'Equip type',
    'Quantity (prs)', 'CTNS', 'N.W (kgs)', 'G.W (kgs)', 'CBM', 'RTD', 'SWED',
    ' Place of CFS/CY drop off', 'Shortage QTy', 'FI/DI schedule', 'Actual FI Date', 'Inspection Status', 'No. of Micro pak (strip)',
  ];
  ws.addRow(headers); // dòng 6

  for (const r of rows) {
    const dRow = ws.addRow([
      r.swed_month ?? '', formatDateTimeDisplay(r.si_vgm_cutoff), formatDateTimeDisplay(r.cfs_cy_cutoff), formatDateTimeDisplay(r.exit_factory_datetime),
      r.invoice_no ?? '', formatDateDisplay(r.invoice_date), r.pp_number ?? '', r.forwarder_booking_no ?? '', r.shipment_status ?? '',
      r.po_number ?? '', r.factory_po_number, r.buyer_item_number ?? '', r.color_description ?? '', r.destination_country ?? '',
      r.warehouse_code ?? '', r.shipment_method ?? '', r.style_description ?? '', r.gender ?? '', r.order_type ?? '', r.equip_type ?? '',
      r.quantity_prs, r.ctns ?? '', r.nw_kgs !== null ? Number(r.nw_kgs.toFixed(2)) : '', r.gw_kgs !== null ? Number(r.gw_kgs.toFixed(2)) : '', r.cbm !== null ? Number(r.cbm.toFixed(3)) : '',
      formatDateDisplay(r.rtd), formatDateDisplay(r.swed),
      r.place_of_cfs_cy ?? '', '', formatDateDisplay(r.fi_di_schedule), formatDateDisplay(r.actual_fi_date), r.inspection_status ?? '', r.no_of_micro_pak ?? '',
    ]);
    dRow.eachCell((cell, cIdx) => {
      if ([21, 22, 33].includes(cIdx) && typeof cell.value === 'number') cell.numFmt = '#,##0';
      else if ([23, 24].includes(cIdx) && typeof cell.value === 'number') cell.numFmt = '#,##0.00';
      else if (cIdx === 25 && typeof cell.value === 'number') cell.numFmt = '#,##0.000';
    });
  }

  applyNavyReportStyle(ws, {
    titleEn: 'SHIPMENT SCHEDULE',
    titleVi: 'KẾ HOẠCH XUẤT HÀNG',
    titleStartRow: 3,
    headerRowIndex: 6,
    firstDataRow: 7,
    lastDataRow: 6 + rows.length,
    lastColIndex: headers.length,
    statusColIndex: 9,
    qtyColIndexes: [21, 22, 23, 24, 25, 33],
    dateColIndexes: [1, 4, 6, 26, 27, 31],
  });

  // Dua SHIPMENT SCHEDULE va KE HOACH XUAT HANG ve ngay phia tren cot Invoice Number (cot E = 5)
  try {
    ws.unMergeCells(3, 1, 3, headers.length);
    ws.unMergeCells(4, 1, 4, headers.length);
  } catch {
    // Bo qua neu chua merge
  }
  const tEn = ws.getCell(3, 5);
  const tVi = ws.getCell(4, 5);
  ws.getCell(3, 1).value = null;
  ws.getCell(4, 1).value = null;
  tEn.value = 'SHIPMENT SCHEDULE';
  tEn.font = { name: 'Arial', size: 14, bold: true, color: { argb: 'FF1E3A5F' } };
  tEn.alignment = { horizontal: 'center', vertical: 'middle' };
  tVi.value = 'KẾ HOẠCH XUẤT HÀNG';
  tVi.font = { name: 'Arial', size: 10, italic: true, color: { argb: 'FF4B5563' } };
  tVi.alignment = { horizontal: 'center', vertical: 'middle' };

  applyCustomColumnWidths(ws, 6, 7, 6 + rows.length, headers.length);

  await highlightChangesAndSaveSnapshot(
    ws,
    'wsv_snapshot_shipment_schedule_v2',
    rows.map((r) => String(r.factory_po_number ?? '').trim() + '|' + String(r.po_number ?? '').trim()),
    7,
    headers.length,
    [4]
  );

  await triggerExcelDownload(wb, `02.Shipment_schedule_${todayTag()}.xlsx`);
}

/**
 * PHỤ 4: Xuất 03.Weekly loading plan_YYYY.MM.DD.xlsx (Sheet 'Loading plan', 44 cột A -> AR)
 * - GIỮ NGUYÊN 100% màu sắc, font chữ, bố cục template gốc của khách hàng
 * - Luôn ẩn 3 cột A, B, C (B1, B2, B3)
 * - Chiều cao dòng dữ liệu = 19.5
 * - Chiều rộng cột = data dài nhất + 15 (header dài tự xuống dòng căn giữa)
 */
export async function exportWeeklyLoadingPlan(rows: LoadPlanRow[]) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Loading plan', {
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });

  const groupRow = [
    '', '', '', 'Formular', 'Nexus', 'Nexus', 'Nexus', 'Nexus', 'Nexus', 'Nexus', 'FTY', 'FTY', 'FTY', 'FTY',
    'Nexus', 'FTY', 'Nexus', 'Nexus', 'Nexus', 'Nexus', 'Nexus _ Not must fill', 'Nexus (YYYY/MM/DD)', 'Nexus (YYYY/MM/DD)',
    'Nexus', 'Nexus', 'Nexus', 'Nexus', 'Nexus', 'Nexus', 'Nexus', 'FTY', 'FTY', 'FTY', 'FTY',
    'Nexus (YYYY/MM/DD)', 'FTY', 'FTY (YYYY/MM/DD)', 'FTY (YYYY/MM/DD)', 'FTY', 'FTY', 'FTY', 'Nexus', 'Nexus', 'Nexus',
  ];
  const r1 = ws.addRow(groupRow);
  r1.height = 15;
  r1.eachCell((cell, cIdx) => {
    cell.font = { name: 'Calibri', size: 8, bold: true, color: { argb: 'FF334155' } };
    if (cIdx >= 4) {
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    }
  });

  const headers = [
    'B1', 'B2', 'B3', 'SWED MONTH', 'Final Destination', 'Country', 'VB#', 'VB Status', 'Latest VB modify date', 'TP#',
    'Forwarder booking#', 'Forwarder booking received date', 'Forwarder name (LSP)', 'Shipment status',
    'Nexus PO#', 'FTY PO#', 'Model name', 'Buyer Item #', 'Color', 'Gender', 'Packing Plan#',
    'SWED (Exgo)', 'Est Cargo Ready date in VB', 'Ship mode', 'PRS', 'CTNS', 'N.W', 'G.W', 'CBM',
    'Equipment Type', 'FTY remark', 'FTY Equipment remark', 'New SWED (Exgo)', 'Late VB Reason',
    'Actual Ship Date', 'SI/Cargo cut off time (LSP request)', 'ETD', 'ATD', 'Container#', 'Seal#', 'Invoice#',
    'Order Type', 'Season', 'Vendor name',
  ];
  const r2 = ws.addRow(headers);
  r2.height = 31.5;
  r2.eachCell((cell, cIdx) => {
    cell.font = { name: 'Calibri', size: 8, bold: true, color: { argb: 'FF0F172A' } };
    if (cIdx >= 4) {
      const isFty = [11, 12, 13, 14, 16, 31, 32, 33, 34, 36, 37, 38, 39, 40, 41].includes(cIdx);
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: isFty ? 'FFFFF2CB' : 'FFDEEAF6' },
      };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.border = thinBorder;
    } else {
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    }
  });

  for (const r of rows) {
    const dRow = ws.addRow([
      '', '', '', r.swed_month ?? '', r.final_destination_nxs || r.final_destination || '', r.destination_country ?? '',
      r.vendor_booking_no ?? '', r.pts_status ?? '', formatDateSlash(r.pts_created_date), r.nexus_booking_tp ?? '',
      r.forwarder_booking_no ?? '', formatDateSlash(r.fwd_booking_received_date), r.forwarder_name ?? '', r.shipment_status ?? '',
      r.po_number ?? '', r.factory_po_number, r.style_description ?? '', r.buyer_item_number ?? '', r.color_description ?? '', r.gender ?? '',
      r.pp_number ?? '', formatDateSlash(r.swed), formatDateSlash(r.est_crd_in_vb), r.shipment_method ?? '',
      r.quantity_prs, r.ctns ?? '', r.nw_kgs !== null ? Number(r.nw_kgs.toFixed(2)) : '', r.gw_kgs !== null ? Number(r.gw_kgs.toFixed(2)) : '', r.cbm !== null ? Number(r.cbm.toFixed(3)) : '',
      r.equip_type ?? '', r.fty_remark ?? '', r.fty_equip_remark ?? '', formatDateSlash(r.new_swed), r.late_vb_reason ?? '',
      formatDateSlash(r.actual_ship_date), formatDateTimeDisplay(r.cutoff_time), formatDateSlash(r.vessel_flight_etd), formatDateSlash(r.vessel_atd),
      r.container_no ?? '', r.seal_no ?? '', r.invoice_no ?? '', r.order_type ?? '', r.season ?? '', r.vendor_name ?? 'WSV',
    ]);
    dRow.height = 19.5;
    dRow.eachCell((cell, cIdx) => {
      cell.font = { name: 'Calibri', size: 8, color: { argb: 'FF0F172A' } };
      if (cIdx >= 4) {
        cell.border = thinBorder;
        if ([25, 26, 27, 28, 29].includes(cIdx) && typeof cell.value === 'number') {
          cell.alignment = { horizontal: 'right', vertical: 'middle' };
          if ([27, 28].includes(cIdx)) cell.numFmt = '#,##0.00';
          else if (cIdx === 29) cell.numFmt = '#,##0.000';
          else cell.numFmt = '#,##0';
        } else {
          cell.alignment = { horizontal: 'center', vertical: 'middle' };
        }
      }
    });
  }

  // Luôn ẩn 3 cột A, B, C (B1, B2, B3)
  ws.getColumn(1).hidden = true;
  ws.getColumn(2).hidden = true;
  ws.getColumn(3).hidden = true;

  // Chiều rộng cột = data dài nhất + 15, header dài tự xuống dòng căn giữa
  applyDataDrivenColumnWidths(ws, 2, 3, 2 + rows.length, headers.length, 4, 4);

  const tag = todayTag().replace(/-/g, '.');
  await triggerExcelDownload(wb, `03.Weekly loading plan_${tag}.xlsx`);
}

// ============================================================================
// 03. WEEKLY LOAD PLAN (JSZip XML Injection - giữ nguyên 100% PivotTable sống)
// ============================================================================
function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function toExcelSerial(val: unknown): number | null {
  if (!val) return null;
  const s = String(val).trim();
  if (!s) return null;
  const datePart = s.split(/[ T]/)[0];
  const d = new Date(datePart + 'T00:00:00Z');
  if (Number.isNaN(d.getTime())) return null;
  // Excel epoch: 1899-12-30
  const excelEpoch = Date.UTC(1899, 11, 30);
  return Math.round((d.getTime() - excelEpoch) / 86400000);
}

function colLetter(index: number): string {
  let n = index;
  let s = '';
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function buildCellXml(colIdx: number, rowIdx: number, val: unknown, isDate = false, styleId?: string): string {
  const ref = `${colLetter(colIdx)}${rowIdx}`;
  const sAttr = styleId ? ` s="${styleId}"` : '';
  if (val === null || val === undefined || val === '') {
    return styleId ? `<c r="${ref}"${sAttr}/>` : '';
  }
  if (isDate) {
    const serial = toExcelSerial(val);
    if (serial !== null) {
      return `<c r="${ref}"${sAttr}><v>${serial}</v></c>`;
    }
  }
  if (typeof val === 'number' && Number.isFinite(val)) {
    return `<c r="${ref}"${sAttr}><v>${val}</v></c>`;
  }
  const escaped = escapeXml(String(val));
  return `<c r="${ref}"${sAttr} t="inlineStr"><is><t>${escaped}</t></is></c>`;
}

export async function exportWeeklyLoadPlan(rows: LoadPlanRow[]) {
  const res = await fetch('/templates/weekly-load-plan-template.xlsx');
  if (!res.ok) {
    throw new Error(
      'Chưa tìm thấy file mẫu /templates/weekly-load-plan-template.xlsx.'
    );
  }
  const buffer = await res.arrayBuffer();
  const zip = await JSZip.loadAsync(buffer);

  const sheetFile = zip.file('xl/worksheets/sheet1.xml');
  if (!sheetFile) {
    throw new Error('Không tìm thấy xl/worksheets/sheet1.xml trong file mẫu.');
  }

  let xml = await sheetFile.async('string');

  // Giữ nguyên phần đầu đến hết dòng 2 (header dòng 1 & 2)
  const sheetDataStart = xml.indexOf('<sheetData');
  const sheetDataEnd = xml.indexOf('</sheetData>');
  if (sheetDataStart === -1 || sheetDataEnd === -1) {
    throw new Error('Cấu trúc sheet1.xml không hợp lệ.');
  }

  const openTagEnd = xml.indexOf('>', sheetDataStart) + 1;
  const innerData = xml.slice(openTagEnd, sheetDataEnd);

  // Tìm vị trí kết thúc của row 2
  const row2Match = innerData.match(/<row[^>]*\br="2"[^>]*>[\s\S]*?<\/row>/);
  const headerRowsXml = row2Match
    ? innerData.slice(0, (row2Match.index ?? 0) + row2Match[0].length)
    : '';

  // Lấy style index (s="...") của từng cột từ dòng 3 mẫu gốc để giữ nguyên định dạng ngày/số/border/font
  const colStyles: Record<string, string> = {};
  const row3Match = innerData.match(/<row[^>]*\br="3"[^>]*>[\s\S]*?<\/row>/);
  if (row3Match) {
    const cellRegex = /<c[^>]*\br="([A-Z]+)3"[^>]*>/g;
    let m: RegExpExecArray | null;
    while ((m = cellRegex.exec(row3Match[0])) !== null) {
      const sMatch = m[0].match(/\bs="(\d+)"/);
      if (sMatch) colStyles[m[1]] = sMatch[1];
    }
  }

  // Xây dựng các dòng dữ liệu mới từ dòng 3 trở đi
  const dataRowsXml: string[] = [];
  let rIdx = 3;

  for (const r of rows) {
    const rAny = r as unknown as Record<string, any>;
    const cells: string[] = [];

    const st = (c: number) => colStyles[colLetter(c)];
    // D (4): SWED MONTH định dạng text "MM.YYYY" lấy từ Ship Window End Date (r.swed)
    const toMmYyyy = (val: unknown): string => {
      if (!val) return '';
      const s = String(val).trim();
      const datePart = s.split(/[ T]/)[0];
      const d = new Date(datePart + 'T00:00:00Z');
      if (Number.isNaN(d.getTime())) return '';
      const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
      const yyyy = d.getUTCFullYear();
      return `${mm}.${yyyy}`;
    };
    const swedMonthText =
      toMmYyyy(r.swed) ||
      toMmYyyy(r.new_swed) ||
      toMmYyyy(rAny.ship_window_end_date ?? rAny.ship_window_end) ||
      String(r.swed_month || '').trim();
    cells.push(buildCellXml(4, rIdx, swedMonthText, false, st(4)));

    cells.push(buildCellXml(5, rIdx, rAny.final_destination_nxs ?? rAny.final_destination ?? '', false, st(5)));
    cells.push(buildCellXml(6, rIdx, r.destination_country ?? '', false, st(6)));
    cells.push(buildCellXml(7, rIdx, rAny.vendor_booking_no ?? '', false, st(7)));
    cells.push(buildCellXml(8, rIdx, rAny.pts_status ?? '', false, st(8)));
    cells.push(buildCellXml(9, rIdx, rAny.pts_created_date, true, st(9)));
    cells.push(buildCellXml(10, rIdx, rAny.nexus_booking_tp ?? rAny.nexus_booking_no ?? rAny.nexus_booking ?? rAny.tp_number ?? rAny.tp_no ?? '', false, st(10)));
    cells.push(buildCellXml(11, rIdx, rAny.forwarder_booking_no ?? '', false, st(11)));
    cells.push(buildCellXml(12, rIdx, rAny.fwd_booking_received_date, true, st(12)));
    cells.push(buildCellXml(13, rIdx, rAny.forwarder_name ?? '', false, st(13)));
    cells.push(buildCellXml(14, rIdx, r.shipment_status ?? '', false, st(14)));
    cells.push(buildCellXml(15, rIdx, r.po_number ?? '', false, st(15)));
    cells.push(buildCellXml(16, rIdx, r.factory_po_number ?? '', false, st(16)));
    cells.push(buildCellXml(17, rIdx, r.style_description ?? '', false, st(17)));
    cells.push(buildCellXml(18, rIdx, r.buyer_item_number ?? '', false, st(18)));
    cells.push(buildCellXml(19, rIdx, r.color_description ?? '', false, st(19)));
    cells.push(buildCellXml(20, rIdx, r.gender ?? '', false, st(20)));
    cells.push(buildCellXml(21, rIdx, rAny.packing_plan_number ?? rAny.packing_plan_no ?? rAny.pp_number ?? rAny.pp_no ?? rAny.packing_plan ?? '', false, st(21)));
    cells.push(buildCellXml(22, rIdx, r.swed, true, st(22)));
    cells.push(buildCellXml(23, rIdx, rAny.est_cargo_ready_date_in_vb ?? rAny.est_cargo_ready_date ?? rAny.est_cargo_ready ?? rAny.rtd ?? '', true, st(23)));
    cells.push(buildCellXml(24, rIdx, r.shipment_method ?? '', false, st(24)));
    cells.push(buildCellXml(25, rIdx, Number(r.quantity_prs ?? 0), false, st(25)));
    cells.push(buildCellXml(26, rIdx, Number(rAny.ctns ?? 0), false, st(26)));
    cells.push(buildCellXml(27, rIdx, Number(rAny.nw_kgs ?? 0), false, st(27)));
    cells.push(buildCellXml(28, rIdx, Number(rAny.gw_kgs ?? 0), false, st(28)));
    cells.push(buildCellXml(29, rIdx, Number(rAny.cbm ?? 0), false, st(29)));
    cells.push(buildCellXml(30, rIdx, rAny.equip_type ?? '', false, st(30)));
    cells.push(buildCellXml(31, rIdx, rAny.fty_remark ?? '', false, st(31)));
    cells.push(buildCellXml(32, rIdx, rAny.fty_equipment_remark ?? '', false, st(32)));
    cells.push(buildCellXml(33, rIdx, rAny.new_swed, true, st(33)));
    cells.push(buildCellXml(34, rIdx, rAny.late_vb_reason ?? '', false, st(34)));
    cells.push(buildCellXml(35, rIdx, r.actual_ship_date ?? rAny.actual_ship_date, true, st(35)));
    cells.push(buildCellXml(36, rIdx, rAny.si_vgm_cutoff ?? rAny.cfs_cy_cutoff ?? '', false, st(36)));
    const isFcl = String(rAny.equip_type ?? '').toUpperCase().includes('FCL');
    const etdVal = rAny.vessel_or_flight_etd ?? rAny.vessel_flight_etd ?? rAny.etd ?? rAny.vessel_flight_etd ?? '';
    const atdVal = rAny.vessel_or_flight_atd ?? rAny.vessel_flight_atd ?? rAny.atd ?? rAny.vessel_atd ?? rAny.vessel_flight_atd_departed ?? '';
    cells.push(buildCellXml(37, rIdx, etdVal, true, st(37)));
    cells.push(buildCellXml(38, rIdx, atdVal, true, st(38)));
    cells.push(buildCellXml(39, rIdx, isFcl ? (rAny.cont_truck_no ?? rAny.container_no ?? '') : '', false, st(39)));
    cells.push(buildCellXml(40, rIdx, isFcl ? (rAny.seal_no ?? '') : '', false, st(40)));
    cells.push(buildCellXml(41, rIdx, rAny.invoice_no ?? '', false, st(41)));
    cells.push(buildCellXml(42, rIdx, r.order_type ?? rAny.order_type ?? '', false, st(42)));
    cells.push(buildCellXml(43, rIdx, rAny.season ?? '', false, st(43)));
    cells.push(buildCellXml(44, rIdx, rAny.vendor_name ?? 'WSV', false, st(44)));

    dataRowsXml.push(`<row r="${rIdx}">${cells.filter(Boolean).join('')}</row>`);
    rIdx++;
  }

  // Ghi lại sheet1.xml (chỉ đổi sheetData, giữ nguyên toàn bộ định dạng/table/pivot của file)
  xml =
    xml.slice(0, openTagEnd) +
    headerRowsXml +
    dataRowsXml.join('') +
    xml.slice(sheetDataEnd);

  zip.file('xl/worksheets/sheet1.xml', xml);

  // Tự động bật refreshOnLoad="1" cho tất cả PivotCache để mở Excel là PivotTable tự cập nhật ngay
  const cacheFiles = Object.keys(zip.files).filter((name) =>
    /^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/i.test(name)
  );
  for (const name of cacheFiles) {
    const f = zip.file(name);
    if (!f) continue;
    let cXml = await f.async('string');
    if (cXml.includes('refreshOnLoad=')) {
      cXml = cXml.replace(/refreshOnLoad="[^"]*"/g, 'refreshOnLoad="1"');
    } else {
      cXml = cXml.replace('<pivotCacheDefinition ', '<pivotCacheDefinition refreshOnLoad="1" ');
    }
    zip.file(name, cXml);
  }

  const outBlob = await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });

  const url = URL.createObjectURL(outBlob);
  const a = document.createElement('a');
  const tag = todayTag().replace(/-/g, '.');
  a.href = url;
  a.download = `WSV_Weekly loading plan_${tag}.xlsx`;
  a.click();
  URL.revokeObjectURL(url);
}