'use client';
import { useLanguage } from '@/components/LanguageProvider';
import { useAuth } from '@/components/AuthProvider';

import React, { useEffect, useState, useMemo, useRef } from 'react';
import Link from 'next/link';
import ExcelJS from 'exceljs';
import { supabase } from '@/lib/supabase';

type SizeMap = Record<string, number>;

type PackingListRow = {
  buyer_item_number?: string | null;
  destination_country?: string | null;
  warehouse_code?: string | null;
  order_type?: string | null;
  ship_window_end_date?: string | null;
  id: string;
  invoice_no: string;
  po_number: string;
  factory_po_number: string;
  color: string;
  qty: number;
  ctns: number;
  nw: number;
  gw: number;
  cbm: number;
  size_breakdown?: SizeMap | null;
  file_name: string;
  file_path: string;
  file_size: number;
  status: 'active' | 'archived';
  note: string;
  uploaded_at: string;
  updated_at: string;
};

type ParsedPklData = {
  po_number: string;
  factory_po_number: string;
  color: string;
  qty: number;
  ctns: number;
  nw: number;
  gw: number;
  cbm: number;
  size_breakdown: SizeMap;
};

type DiffItem = {
  field: string;
  oldVal: string;
  newVal: string;
};

type ConflictItem = {
  file: File;
  parsed: ParsedPklData;
  existing: PackingListRow;
  status: 'SAME' | 'DIFF';
  diffs: DiffItem[];
};

type CellCoord = { r: number; c: number };

const PKL_COLUMNS = [
  { key: 'stt', label: 'STT', align: 'text-center' },
  { key: 'po_number', label: 'PO Number', align: 'text-left font-medium' },
  { key: 'factory_po_number', label: 'Factory PO', align: 'text-left' },
  { key: 'buyer_item_number', label: 'Buyer Item Number', align: 'text-left' },
  { key: 'color', label: 'Color', align: 'text-left' },
  { key: 'destination_country', label: 'Destination Country', align: 'text-left' },
  { key: 'warehouse_code', label: 'Warehouse Code', align: 'text-left' },
  { key: 'order_type', label: 'Order Type', align: 'text-center' },
  { key: 'qty', label: 'QTY', align: 'text-right' },
  { key: 'ctns', label: 'CTNS', align: 'text-right' },
  { key: 'nw', label: 'N.W', align: 'text-right' },
  { key: 'gw', label: 'G.W', align: 'text-right' },
  { key: 'cbm', label: 'CBM', align: 'text-right' },
  { key: 'file_name', label: 'Tên file', align: 'text-left font-medium text-slate-800' },
  { key: 'ship_window_end_date', label: 'Ship Window End Date', align: 'text-left text-slate-600' },
  { key: 'note', label: 'Ghi chú', align: 'text-left text-slate-600' },
] as const;

type PklColKey = (typeof PKL_COLUMNS)[number]['key'];

function getCellPrimitive(value: ExcelJS.CellValue): string | number | null {
  if (value === null || value === undefined) return null;
  if (typeof value === 'object') {
    if ('result' in value && value.result !== undefined && value.result !== null) {
      return typeof value.result === 'number' || typeof value.result === 'string'
        ? value.result
        : String(value.result);
    }
    if ('richText' in value && Array.isArray(value.richText)) {
      return value.richText.map((t) => t.text).join('');
    }
    if ('text' in value && value.text !== undefined) {
      return String(value.text);
    }
    return null;
  }
  if (typeof value === 'number' || typeof value === 'string') return value;
  return String(value);
}

function toNum(value: ExcelJS.CellValue): number {
  const p = getCellPrimitive(value);
  if (p === null || p === '') return 0;
  if (typeof p === 'number') return Number.isFinite(p) ? p : 0;
  const cleaned = String(p).replace(/,/g, '').trim();
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function toStr(value: ExcelJS.CellValue): string {
  const p = getCellPrimitive(value);
  if (p === null) return '';
  return String(p).trim();
}

async function parsePackingListBuffer(buffer: ArrayBuffer): Promise<ParsedPklData> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);

  const ws =
    wb.getWorksheet('Template') ||
    wb.worksheets.find((s) => s.name.trim().toLowerCase() === 'template') ||
    wb.worksheets[0];

  const result: ParsedPklData = {
    po_number: '',
    factory_po_number: '',
    color: '',
    qty: 0,
    ctns: 0,
    nw: 0,
    gw: 0,
    cbm: 0,
    size_breakdown: {},
  };

  if (!ws) return result;

  const maxRow = Math.min(ws.rowCount || 60, 120);
  const maxCol = Math.min(ws.columnCount || 40, 60);

  let poRow = 0;
  let poCol = 0;
  let factoryPoCol = 0;
  let summaryHeaderRow = 0;
  let totalCol = 0;
  let labelCol = 0;
  let colorRow = 0;
  let colorCol = 0;
  let qtyRow = 0;

  for (let r = 1; r <= maxRow; r++) {
    const row = ws.getRow(r);
    for (let c = 1; c <= maxCol; c++) {
      const txt = toStr(row.getCell(c).value).toLowerCase();
      if (!txt) continue;

      if (!poRow && (txt.includes('customer po') || txt.includes('po number'))) {
        poRow = r;
        poCol = c;
        summaryHeaderRow = r;
      }
      if (!factoryPoCol && txt.includes('factory po')) {
        factoryPoCol = c;
      }
      if (summaryHeaderRow === r && !totalCol && txt === 'total') {
        totalCol = c;
      }
      if (!labelCol && txt === 'size') {
        labelCol = c;
      }
      if (!colorRow && txt === 'color') {
        colorRow = r;
        colorCol = c;
      }
    }
  }

  if (poRow > 0 && poCol > 0) {
    result.po_number = toStr(ws.getRow(poRow + 1).getCell(poCol).value);
  }
  if (poRow > 0 && factoryPoCol > 0) {
    result.factory_po_number = toStr(ws.getRow(poRow + 1).getCell(factoryPoCol).value);
  }

  // Tu dong do lai summaryHeaderRow, labelCol, totalCol theo dung tieu de 'Size' & 'TOTAL'
  let dynHeaderRow = 0;
  let dynLabelCol = 0;
  let dynTotalCol = 0;
  for (let r = 1; r <= maxRow; r++) {
    const row = ws.getRow(r);
    let foundSizeCol = 0;
    let foundTotalCol = 0;
    for (let c = 1; c <= 40; c++) {
      const txt = toStr(row.getCell(c).value).toLowerCase().trim();
      if (txt === 'size') foundSizeCol = c;
      if (foundSizeCol > 0 && c > foundSizeCol && txt === 'total') {
        foundTotalCol = c;
        break;
      }
    }
    if (foundSizeCol > 0 && foundTotalCol > 0) {
      dynHeaderRow = r;
      dynLabelCol = foundSizeCol;
      dynTotalCol = foundTotalCol;
      break;
    }
  }
  if (dynHeaderRow > 0) {
    summaryHeaderRow = dynHeaderRow;
    labelCol = dynLabelCol;
    totalCol = dynTotalCol;
  }

  if (summaryHeaderRow > 0 && labelCol > 0 && totalCol > 0) {
    for (let r = summaryHeaderRow + 1; r <= Math.min(maxRow, summaryHeaderRow + 15); r++) {
      const label = toStr(ws.getRow(r).getCell(labelCol).value).toLowerCase().trim();
      if (!label) continue;
      if (label.includes('group size')) continue;
      const val = toNum(ws.getRow(r).getCell(totalCol).value);
      if (label.includes('quantity') || label === 'qty' || label.includes('pair')) {
        result.qty = val;
        qtyRow = r;
      } else if (label.includes('no. of carton') || label === 'cartons' || label === 'ctns') {
        result.ctns = val;
      } else if (label.includes('net weight') || label === 'n.w') result.nw = val;
      else if (label.includes('gross weight') || label === 'g.w') result.gw = val;
      else if (label.includes('volume') || label.includes('cbm')) result.cbm = val;
    }

    // Doc chi tiet so luong theo tung Size tu bang Summary (cot sau labelCol den truoc totalCol)
    const sizeRowHeader = ws.getRow(qtyRow > 1 ? qtyRow - 1 : summaryHeaderRow);
    const sizeRowQty = ws.getRow(qtyRow > 0 ? qtyRow : summaryHeaderRow + 1);
    for (let c = labelCol + 1; c < totalCol; c++) {
      const sizeName = toStr(sizeRowHeader.getCell(c).value);
      if (!sizeName) continue;
      const q = toNum(sizeRowQty.getCell(c).value);
      if (q > 0) {
        result.size_breakdown[sizeName] = q;
      }
    }
  }

  if (colorRow > 0 && colorCol > 0) {
    for (let r = colorRow + 1; r <= maxRow; r++) {
      const val = toStr(ws.getRow(r).getCell(colorCol).value);
      if (val) {
        result.color = val;
        break;
      }
    }
  }

  if (!result.po_number) result.po_number = toStr(ws.getCell('A8').value);
  if (!result.factory_po_number) result.factory_po_number = toStr(ws.getCell('B8').value);
  if (!result.qty) result.qty = toNum(ws.getCell('AA8').value);
  if (!result.ctns) result.ctns = toNum(ws.getCell('AA9').value);
  if (!result.nw) result.nw = toNum(ws.getCell('AA10').value);
  if (!result.gw) result.gw = toNum(ws.getCell('AA11').value);
  if (!result.cbm) result.cbm = toNum(ws.getCell('AA12').value);

  result.nw = Number(result.nw.toFixed(3));
  result.gw = Number(result.gw.toFixed(3));
  result.cbm = Number(result.cbm.toFixed(4));

  return result;
}

function comparePkl(existing: PackingListRow, incoming: ParsedPklData): { status: 'SAME' | 'DIFF'; diffs: DiffItem[] } {
  const diffs: DiffItem[] = [];

  if ((existing.po_number || '').trim() !== (incoming.po_number || '').trim()) {
    diffs.push({ field: 'PO Number', oldVal: existing.po_number || '-', newVal: incoming.po_number || '-' });
  }
  if ((existing.color || '').trim() !== (incoming.color || '').trim()) {
    diffs.push({ field: 'Color', oldVal: existing.color || '-', newVal: incoming.color || '-' });
  }
  if (Number(existing.qty || 0) !== Number(incoming.qty || 0)) {
    diffs.push({ field: 'QTY', oldVal: String(existing.qty || 0), newVal: String(incoming.qty || 0) });
  }
  if (Number(existing.ctns || 0) !== Number(incoming.ctns || 0)) {
    diffs.push({ field: 'CTNS', oldVal: String(existing.ctns || 0), newVal: String(incoming.ctns || 0) });
  }
  if (Math.abs(Number(existing.nw || 0) - Number(incoming.nw || 0)) > 0.01) {
    diffs.push({ field: 'N.W', oldVal: String(Number(existing.nw || 0).toFixed(2)), newVal: String(Number(incoming.nw || 0).toFixed(2)) });
  }
  if (Math.abs(Number(existing.gw || 0) - Number(incoming.gw || 0)) > 0.01) {
    diffs.push({ field: 'G.W', oldVal: String(Number(existing.gw || 0).toFixed(2)), newVal: String(Number(incoming.gw || 0).toFixed(2)) });
  }
  if (Math.abs(Number(existing.cbm || 0) - Number(incoming.cbm || 0)) > 0.001) {
    diffs.push({ field: 'CBM', oldVal: String(Number(existing.cbm || 0).toFixed(3)), newVal: String(Number(incoming.cbm || 0).toFixed(3)) });
  }

  // So sanh chi tiet tung Size
  const oldSizes: SizeMap = existing.size_breakdown && typeof existing.size_breakdown === 'object' ? existing.size_breakdown : {};
  const newSizes: SizeMap = incoming.size_breakdown || {};
  const allSizeKeys = Array.from(new Set([...Object.keys(oldSizes), ...Object.keys(newSizes)])).sort(
    (a, b) => Number(a) - Number(b) || a.localeCompare(b)
  );

  for (const s of allSizeKeys) {
    const oq = Number(oldSizes[s] || 0);
    const nq = Number(newSizes[s] || 0);
    if (oq !== nq) {
      diffs.push({ field: `Size ${s}`, oldVal: String(oq), newVal: String(nq) });
    }
  }

  return {
    status: diffs.length === 0 ? 'SAME' : 'DIFF',
    diffs,
  };
}

function formatDateTime(iso: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  const dd = String(d.getDate()).padStart(2, '0');
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const mmm = months[d.getMonth()];
  const yyyy = d.getFullYear();
  const hh = String(d.getHours()).padStart(2, '0');
  const mm = String(d.getMinutes()).padStart(2, '0');
  return `${dd}-${mmm}-${yyyy} ${hh}:${mm}`;
}

function formatNum(val: number | null | undefined, digits = 0): string {
  if (val === null || val === undefined || Number.isNaN(Number(val))) return '-';
  const num = Number(val);
  if (num === 0) return '-';
  return digits > 0
    ? num.toLocaleString('en-US', { minimumFractionDigits: digits, maximumFractionDigits: digits })
    : num.toLocaleString('en-US');
}

function estimateTextWidthPt(text: string): number {
  let w = 0;
  for (const ch of text) {
    if (ch >= 'A' && ch <= 'Z') w += 7.2;
    else if (ch >= '0' && ch <= '9') w += 6.2;
    else if (ch === '.' || ch === ',' || ch === ':' || ch === ' ' || ch === '-') w += 3.5;
    else w += 6.0;
  }
  return w;
}

function calcColumnWidthPt(values: string[]): number {
  let maxW = 0;
  for (const v of values) {
    const w = estimateTextWidthPt(v || '');
    if (w > maxW) maxW = w;
  }
  return Math.max(Math.ceil(maxW + 15), 32);
}

function sanitizeStorageFileName(name: string): string {
  return name.replace(/[^a-zA-Z0-9._-]/g, '_');
}

function getDisplayValue(row: PackingListRow, idx: number, key: PklColKey): string {
  switch (key) {
    case 'stt':
      return String(idx + 1);
    case 'po_number':
      return row.po_number || '-';
    case 'factory_po_number':
      return row.factory_po_number || '-';
    case 'buyer_item_number':
      return row.buyer_item_number || '-';
    case 'color':
      return row.color || '-';
    case 'destination_country':
      return row.destination_country || '-';
    case 'warehouse_code':
      return row.warehouse_code || '-';
    case 'order_type':
      return row.order_type || '-';
    case 'qty':
      return formatNum(row.qty, 0);
    case 'ctns':
      return formatNum(row.ctns, 0);
    case 'nw':
      return formatNum(row.nw, 2);
    case 'gw':
      return formatNum(row.gw, 2);
    case 'cbm':
      return formatNum(row.cbm, 3);
    case 'file_name':
      return row.file_name || '-';
    case 'ship_window_end_date':
      if (!row.ship_window_end_date) return '-';
      try {
        const d = new Date(row.ship_window_end_date);
        if (Number.isNaN(d.getTime())) return String(row.ship_window_end_date);
        const months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
        return `${String(d.getDate()).padStart(2, '0')}-${months[d.getMonth()]}-${d.getFullYear()}`;
      } catch {
        return String(row.ship_window_end_date);
      }
    case 'ship_window_end_date':
      return formatDateTime(row.uploaded_at);
    case 'note':
      return row.note || '-';
    default:
      return '';
  }
}


type PreviewCell = {
  text: string;
  colSpan: number;
  rowSpan: number;
  bg?: string;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  align?: 'left' | 'center' | 'right';
  isSizeCol?: boolean;
  isTotalCol?: boolean;
};

async function extractSummaryTableFromExcel(buffer: ArrayBuffer): Promise<PreviewCell[][] | null> {
  const ExcelJS = (await import('exceljs')).default;
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  const ws =
    wb.getWorksheet('Template') ||
    wb.worksheets.find((s) => s.name.trim().toLowerCase() === 'template') ||
    wb.worksheets[0];
  if (!ws) return null;

  const cellText = (v: unknown): string => {
    if (v === null || v === undefined) return '';
    if (typeof v === 'object') {
      const o = v as Record<string, unknown>;
      if ('result' in o) return cellText(o.result);
      if ('text' in o) return String(o.text ?? '').trim();
      if (Array.isArray(o.richText)) {
        return o.richText.map((rt: any) => rt?.text ?? '').join('').trim();
      }
      return '';
    }
    return String(v).trim();
  };

  // Tim dong bat dau (Style:) va dong ket thuc (Volume (cbm))
  let startRow = 0;
  let endRow = 0;
  let maxCol = 0;
  const limitRow = Math.min(ws.rowCount || 80, 80);
  for (let r = 1; r <= limitRow; r++) {
    const row = ws.getRow(r);
    for (let col = 1; col <= 40; col++) {
      const t = cellText(row.getCell(col).value).toLowerCase();
      if (!t) continue;
      if (!startRow && (t.startsWith('style') || t === 'carton size')) startRow = r;
      if (!endRow && t.includes('volume') && t.includes('cbm')) endRow = r;
      if (t.includes('details packing list')) { if (!endRow) endRow = r - 1; break; }
      if (t === 'total' && col > maxCol) maxCol = col;
    }
  }
  if (!startRow) return null;
  if (!endRow || endRow < startRow) endRow = Math.min(startRow + 11, limitRow);
  if (maxCol < 10) maxCol = Math.min(ws.columnCount || 27, 30);

  // Lay thong tin merge
  const merges: Record<string, { top: number; left: number; bottom: number; right: number }> = {};
  const modelMerges: string[] = (ws as any)._merges
    ? Object.keys((ws as any)._merges)
    : [];
  const decodeCol = (letters: string) => {
    let n = 0;
    for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n;
  };
  for (const mKey of modelMerges) {
    const m = (ws as any)._merges[mKey];
    const rng = m?.model;
    if (rng) {
      merges[`${rng.top}:${rng.left}`] = {
        top: rng.top,
        left: rng.left,
        bottom: rng.bottom,
        right: rng.right,
      };
    } else if (typeof mKey === 'string' && mKey.includes(':')) {
      const [a, b] = mKey.split(':');
      const ma = a.match(/^([A-Z]+)(\d+)$/);
      const mb = b.match(/^([A-Z]+)(\d+)$/);
      if (ma && mb) {
        const left = decodeCol(ma[1]);
        const top = parseInt(ma[2], 10);
        const right = decodeCol(mb[1]);
        const bottom = parseInt(mb[2], 10);
        merges[`${top}:${left}`] = { top, left, bottom, right };
      }
    }
  }

  const covered = new Set<string>();
  const argbToHex = (argb?: string) => {
    if (!argb || argb.length < 6) return undefined;
    const hex = argb.length === 8 ? argb.slice(2) : argb;
    if (/^f{6}$/i.test(hex) || /^0{6}$/i.test(hex)) return undefined;
    return `#${hex}`;
  };

  let sizeStartCol = 0;
  let sizeEndCol = 0;
  for (let r = startRow; r <= endRow; r++) {
    const row = ws.getRow(r);
    let foundSz = 0;
    let foundTot = 0;
    for (let col = 1; col <= maxCol; col++) {
      const t = cellText(row.getCell(col).value).toLowerCase().trim();
      if (t === 'size') foundSz = col;
      if (foundSz > 0 && col > foundSz && t === 'total') {
        foundTot = col;
        break;
      }
    }
    if (foundSz > 0 && foundTot > 0) {
      sizeStartCol = foundSz + 1;
      sizeEndCol = foundTot - 1;
      break;
    }
  }

  const out: PreviewCell[][] = [];
  for (let r = startRow; r <= endRow; r++) {
    const rowCells: PreviewCell[] = [];
    for (let col = 1; col <= maxCol; col++) {
      if (covered.has(`${r}:${col}`)) continue;
      const mg = merges[`${r}:${col}`];
      let colSpan = 1;
      let rowSpan = 1;
      if (mg) {
        colSpan = Math.min(mg.right, maxCol) - mg.left + 1;
        rowSpan = Math.min(mg.bottom, endRow) - mg.top + 1;
        for (let rr = r; rr < r + rowSpan; rr++) {
          for (let cc = col; cc < col + colSpan; cc++) {
            if (rr !== r || cc !== col) covered.add(`${rr}:${cc}`);
          }
        }
      }
      const cell = ws.getRow(r).getCell(col);
      let txt = cellText(cell.value);
      // Format so dep cho weight / cbm
      const rawVal =
        typeof cell.value === 'object' && cell.value && 'result' in (cell.value as any)
          ? (cell.value as any).result
          : cell.value;
      if (typeof rawVal === 'number') {
        if (rawVal === 0) {
          txt = '';
        } else {
          const nf = String(cell.numFmt || '');
          if (nf.includes('0.000')) txt = rawVal.toFixed(3);
          else if (nf.includes('0.00')) txt = rawVal.toFixed(2);
        }
      } else if (/^0(\.0+)?$/.test(txt.trim())) {
        txt = '';
      }
      const fill = cell.fill as any;
      const bg = fill?.fgColor?.argb ? argbToHex(fill.fgColor.argb) : undefined;
      const fontColor = cell.font?.color?.argb ? argbToHex(cell.font.color.argb) : undefined;
      const alignRaw = cell.alignment?.horizontal;
      const align =
        alignRaw === 'left' || alignRaw === 'right' || alignRaw === 'center'
          ? alignRaw
          : undefined;
      rowCells.push({
        text: txt,
        colSpan,
        rowSpan,
        bg,
        bold: !!cell.font?.bold,
        italic: !!cell.font?.italic,
        color: fontColor,
        align,
        isSizeCol: colSpan === 1 && sizeStartCol > 0 && col >= sizeStartCol && col <= sizeEndCol,
        isTotalCol: colSpan === 1 && sizeEndCol > 0 && col === sizeEndCol + 1,
      });
    }
    const joinedRow = rowCells.map((cell) => cell.text.toLowerCase()).join(' ');
    if (joinedRow.includes('details packing list') || joinedRow.includes('pair per carton')) break;
    out.push(rowCells);
  }
  return out;
}

export default function PackingListPage() {
  const { hasPermission } = useAuth();
  const [rows, setRows] = useState<PackingListRow[]>([]);
  const [loading, setLoading] = useState(true);
  const [activeTab, setActiveTab] = useState<'active' | 'archived'>('active');
  const [search, setSearch] = useState('');
  const { locale } = useLanguage();
  const isEn = locale === 'en';
  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const [notice, setNotice] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);
  const [busyAction, setBusyAction] = useState(false);
  const [previewOpen, setPreviewOpen] = useState(false);
  const [previewTables, setPreviewTables] = useState<Record<string, PreviewCell[][] | 'loading' | 'error'>>({});

  
  const [backfilling, setBackfilling] = useState(false);

  const [selStart, setSelStart] = useState<CellCoord | null>(null);
  const [selEnd, setSelEnd] = useState<CellCoord | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const selRef = useRef<{ start: CellCoord | null; end: CellCoord | null }>({ start: null, end: null });

  const [showUpload, setShowUpload] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [selectedFiles, setSelectedFiles] = useState<File[]>([]);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Popup doi chieu trung Factory PO (SAME / DIFF)
  const [conflicts, setConflicts] = useState<ConflictItem[]>([]);
  const [applyingConflicts, setApplyingConflicts] = useState(false);

  const [editingRow, setEditingRow] = useState<PackingListRow | null>(null);
  const [editPo, setEditPo] = useState('');
  const [editFactoryPo, setEditFactoryPo] = useState('');
  const [editColor, setEditColor] = useState('');
  const [editQty, setEditQty] = useState('');
  const [editCtns, setEditCtns] = useState('');
  const [editNw, setEditNw] = useState('');
  const [editGw, setEditGw] = useState('');
  const [editCbm, setEditCbm] = useState('');
  const [editNote, setEditNote] = useState('');
  const [savingEdit, setSavingEdit] = useState(false);

  const showNotice = (type: 'ok' | 'err', text: string) => {
    setNotice({ type, text });
    window.setTimeout(() => {
      setNotice((curr) => (curr?.text === text ? null : curr));
    }, 5000);
  };

  const fetchRows = async () => {
    setLoading(true);
    try {
      const [{ data, error }, { data: ssData }] = await Promise.all([
        supabase
          .from('packing_lists')
          .select('*')
          .order('factory_po_number', { ascending: true }),
        supabase
          .from('shipping_summary')
          .select('factory_po_number, buyer_item_number, destination_country, warehouse_code, order_type, ship_window_end_date'),
      ]);
      if (error) throw error;

      const ssMap = new Map<string, {
        buyer_item_number?: string | null;
        destination_country?: string | null;
        warehouse_code?: string | null;
        order_type?: string | null;
        ship_window_end_date?: string | null;
      }>();
      for (const s of ssData ?? []) {
        const key = String(s.factory_po_number ?? '').trim().toLowerCase();
        if (key && !ssMap.has(key)) {
          ssMap.set(key, s);
        }
      }

      const merged = (data ?? []).map((r) => {
        const key = String(r.factory_po_number ?? '').trim().toLowerCase();
        const ss = ssMap.get(key);
        return {
          ...r,
          buyer_item_number: ss?.buyer_item_number ?? null,
          destination_country: ss?.destination_country ?? null,
          warehouse_code: ss?.warehouse_code ?? null,
          order_type: ss?.order_type ?? null,
          ship_window_end_date: ss?.ship_window_end_date ?? null,
        } as PackingListRow;
      });
      setRows(merged);
      setSelectedIds([]);
      setSelStart(null);
      setSelEnd(null);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Không tải được danh sách Packing List';
      showNotice('err', msg);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchRows();
  }, []);

  useEffect(() => {
    selRef.current = { start: selStart, end: selEnd };
  }, [selStart, selEnd]);

  useEffect(() => {
    const onMouseUp = () => setIsDragging(false);
    window.addEventListener('mouseup', onMouseUp);
    return () => window.removeEventListener('mouseup', onMouseUp);
  }, []);

  const filteredRows = useMemo(() => {
    const raw = search.trim().toLowerCase();
    const tokens = raw
      ? raw.split(/[\s,;]+/).map((t) => t.trim()).filter(Boolean)
      : [];

    return rows.filter((r) => {
      if (r.status !== activeTab) return false;
      if (tokens.length === 0) return true;
      const haystack = [
        r.po_number || '',
        r.factory_po_number || '',
        r.buyer_item_number || '',
        r.color || '',
        r.destination_country || '',
        r.warehouse_code || '',
        r.order_type || '',
        r.file_name || '',
        r.note || '',
      ]
        .join(' ')
        .toLowerCase();
      return tokens.some((tok) => haystack.includes(tok));
    });
  }, [rows, activeTab, search]);

  useEffect(() => {
    const raw = search.trim().toLowerCase();
    const tokens = raw ? raw.split(/[\s,;]+/).map((t) => t.trim()).filter(Boolean) : [];
    if (tokens.length === 0) return;

    const matchRow = (r: PackingListRow) => {
      const haystack = [
        r.po_number || '',
        r.factory_po_number || '',
        r.buyer_item_number || '',
        r.color || '',
        r.destination_country || '',
        r.warehouse_code || '',
        r.order_type || '',
        r.file_name || '',
        r.note || '',
      ]
        .join(' ')
        .toLowerCase();
      return tokens.some((tok) => haystack.includes(tok));
    };

    const hasInCurrent = rows.some((r) => r.status === activeTab && matchRow(r));
    if (hasInCurrent) return;

    const otherTab = activeTab === 'active' ? 'archived' : 'active';
    const hasInOther = rows.some((r) => r.status === otherTab && matchRow(r));
    if (hasInOther) {
      setActiveTab(otherTab);
    }
  }, [search, rows, activeTab]);

  const filteredRowsRef = useRef<PackingListRow[]>([]);
  useEffect(() => {
    filteredRowsRef.current = filteredRows;
  }, [filteredRows]);

  useEffect(() => {
    const onKeyDown = async (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c' && selRef.current.start && selRef.current.end) {
        const tag = (document.activeElement?.tagName || '').toLowerCase();
        if (tag === 'input' || tag === 'textarea') return;

        const { start, end } = selRef.current;
        const rMin = Math.min(start.r, end.r);
        const rMax = Math.max(start.r, end.r);
        const cMin = Math.min(start.c, end.c);
        const cMax = Math.max(start.c, end.c);

        const list = filteredRowsRef.current;
        const lines: string[] = [];

        for (let r = rMin; r <= rMax; r++) {
          const vals: string[] = [];
          for (let c = cMin; c <= cMax; c++) {
            const col = PKL_COLUMNS[c];
            if (!col) continue;
            if (r === -1) {
              vals.push(col.label);
            } else if (list[r]) {
              const v = getDisplayValue(list[r], r, col.key);
              vals.push(v === '-' ? '' : v);
            }
          }
          lines.push(vals.join('\t'));
        }

        e.preventDefault();
        try {
          await navigator.clipboard.writeText(lines.join('\n'));
          showNotice('ok', `Đã copy vùng chọn (${rMax - rMin + 1} dòng × ${cMax - cMin + 1} cột).`);
        } catch {
          showNotice('err', 'Không copy được vào clipboard.');
        }
      }
      if (e.key === 'Escape') {
        setSelStart(null);
        setSelEnd(null);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const handleCellMouseDown = (r: number, c: number, e: React.MouseEvent) => {
    if (e.button !== 0) return;
    e.preventDefault();
    if (e.shiftKey && selStart) {
      setSelEnd({ r, c });
    } else {
      setSelStart({ r, c });
      setSelEnd({ r, c });
      setIsDragging(true);
    }
  };

  const handleCellMouseEnter = (r: number, c: number) => {
    if (!isDragging) return;
    setSelEnd({ r, c });
  };

  const isCellSelected = (r: number, c: number): boolean => {
    if (!selStart || !selEnd) return false;
    const rMin = Math.min(selStart.r, selEnd.r);
    const rMax = Math.max(selStart.r, selEnd.r);
    const cMin = Math.min(selStart.c, selEnd.c);
    const cMax = Math.max(selStart.c, selEnd.c);
    return r >= rMin && r <= rMax && c >= cMin && c <= cMax;
  };

  const isCellActive = (r: number, c: number): boolean => {
    return selStart?.r === r && selStart?.c === c;
  };

  const colWidths = useMemo(() => {
    const list = filteredRows;
    return {
      stt: calcColumnWidthPt(list.map((_, i) => String(i + 1))),
      po_number: calcColumnWidthPt(list.map((r) => r.po_number || '-')),
      factory_po_number: calcColumnWidthPt(list.map((r) => r.factory_po_number || '-')),
      buyer_item_number: calcColumnWidthPt(list.map((r) => r.buyer_item_number || '-')),
      color: calcColumnWidthPt(list.map((r) => r.color || '-')),
      destination_country: calcColumnWidthPt(list.map((r) => r.destination_country || '-')),
      warehouse_code: calcColumnWidthPt(list.map((r) => r.warehouse_code || '-')),
      order_type: calcColumnWidthPt(list.map((r) => r.order_type || '-')),
      qty: calcColumnWidthPt(list.map((r) => formatNum(r.qty, 0))),
      ctns: calcColumnWidthPt(list.map((r) => formatNum(r.ctns, 0))),
      nw: calcColumnWidthPt(list.map((r) => formatNum(r.nw, 2))),
      gw: calcColumnWidthPt(list.map((r) => formatNum(r.gw, 2))),
      cbm: calcColumnWidthPt(list.map((r) => formatNum(r.cbm, 3))),
      file_name: calcColumnWidthPt(list.map((r) => r.file_name || '-')),
      ship_window_end_date: calcColumnWidthPt(list.map((r) => formatDateTime(r.uploaded_at))),
    };
  }, [filteredRows]);

  const activeCount = useMemo(() => rows.filter((r) => r.status === 'active').length, [rows]);
  const archivedCount = useMemo(() => rows.filter((r) => r.status === 'archived').length, [rows]);

  const allFilteredSelected =
    filteredRows.length > 0 && filteredRows.every((r) => selectedIds.includes(r.id));

  const selectedRows = useMemo(
    () => rows.filter((r) => selectedIds.includes(r.id)),
    [rows, selectedIds]
  );

  useEffect(() => {
    if (!previewOpen) return;
    selectedRows.forEach(async (row) => {
      if (!row.file_path || previewTables[row.id]) return;
      setPreviewTables((prev) => ({ ...prev, [row.id]: 'loading' }));
      try {
        const { data, error } = await supabase.storage
          .from('packing-lists')
          .download(row.file_path);
        if (error || !data) throw error || new Error('Download failed');
        const buf = await data.arrayBuffer();
        const tbl = await extractSummaryTableFromExcel(buf);
        setPreviewTables((prev) => ({ ...prev, [row.id]: tbl || 'error' }));
      } catch {
        setPreviewTables((prev) => ({ ...prev, [row.id]: 'error' }));
      }
    });
  }, [previewOpen, selectedRows]);

  const toggleSelectAll = () => {
    if (allFilteredSelected) {
      setSelectedIds([]);
    } else {
      setSelectedIds(filteredRows.map((r) => r.id));
    }
  };

  const toggleSelectOne = (id: string) => {
    setSelectedIds((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]
    );
  };

  const handleTabChange = (tab: 'active' | 'archived') => {
    setActiveTab(tab);
    setSelectedIds([]);
    setSelStart(null);
    setSelEnd(null);
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    setSelectedFiles(Array.from(e.target.files ?? []));
  };

  const resetUploadModal = () => {
    setSelectedFiles([]);
    if (fileInputRef.current) fileInputRef.current.value = '';
    setShowUpload(false);
  };

  const handleUpload = async (e: React.FormEvent) => {
    e.preventDefault();
    if (selectedFiles.length === 0) {
      showNotice('err', 'Vui lòng chọn ít nhất 1 file Excel Packing List (.xlsx).');
      return;
    }
    setUploading(true);
    let insertedCount = 0;
    const failedNames: string[] = [];
    const detectedConflicts: ConflictItem[] = [];

    try {
      for (let i = 0; i < selectedFiles.length; i++) {
        const file = selectedFiles[i];
        try {
          const buffer = await file.arrayBuffer();
          const parsed = await parsePackingListBuffer(buffer);

          // Kiem tra trung Factory PO voi du lieu dang co tren he thong
          const existing = parsed.factory_po_number
            ? rows.find(
                (r) =>
                  (r.factory_po_number || '').trim().toLowerCase() ===
                  parsed.factory_po_number.trim().toLowerCase()
              )
            : undefined;

          if (existing) {
            const cmp = comparePkl(existing, parsed);
            detectedConflicts.push({
              file,
              parsed,
              existing,
              status: cmp.status,
              diffs: cmp.diffs,
            });
            continue;
          }

          const timestamp = Date.now() + i;
          const safeName = sanitizeStorageFileName(file.name);
          const storagePath = `${timestamp}_${safeName}`;

          const { error: upErr } = await supabase.storage
            .from('packing-lists')
            .upload(storagePath, file, {
              cacheControl: '3600',
              upsert: false,
              contentType: file.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            });
          if (upErr) throw upErr;

          const { error: dbErr } = await supabase.from('packing_lists').insert({
            invoice_no: '',
            po_number: parsed.po_number,
            factory_po_number: parsed.factory_po_number,
            color: parsed.color,
            qty: parsed.qty,
            ctns: parsed.ctns,
            nw: parsed.nw,
            gw: parsed.gw,
            cbm: parsed.cbm,
            size_breakdown: parsed.size_breakdown,
            file_name: file.name,
            file_path: storagePath,
            file_size: file.size,
            status: 'active',
            note: '',
          });
          if (dbErr) throw dbErr;
          insertedCount++;
        } catch (err: any) {
          console.error('Upload Packing List failed:', file.name, err);
          failedNames.push(`${file.name} (${err?.message || 'Unknown error'})`);
        }
      }

      resetUploadModal();
      if (insertedCount > 0) {
        setActiveTab('active');
        await fetchRows();
      }

      if (detectedConflicts.length > 0) {
        setConflicts(detectedConflicts);
        if (insertedCount > 0) {
          showNotice('ok', `Đã thêm mới ${insertedCount} file. Phát hiện ${detectedConflicts.length} file trùng Factory PO cần xác nhận.`);
        }
      } else if (failedNames.length === 0) {
        showNotice('ok', `Đã tải lên và đọc dữ liệu thành công ${insertedCount} file Packing List.`);
      } else {
        showNotice('err', `Thành công ${insertedCount} file, lỗi ${failedNames.length} file: ${failedNames.join(', ')}`);
      }
    } finally {
      setUploading(false);
    }
  };

  const handleConfirmOverwriteAll = async () => {
    if (!hasPermission('packing_list', 'create') && !hasPermission('packing_list', 'edit')) return;
    if (conflicts.length === 0) return;
    setApplyingConflicts(true);
    let okCount = 0;
    try {
      for (let i = 0; i < conflicts.length; i++) {
        const item = conflicts[i];
        try {
          const timestamp = Date.now() + i;
          const safeName = sanitizeStorageFileName(item.file.name);
          const newStoragePath = `${timestamp}_${safeName}`;

          const { error: upErr } = await supabase.storage
            .from('packing-lists')
            .upload(newStoragePath, item.file, {
              cacheControl: '3600',
              upsert: false,
              contentType: item.file.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            });
          if (upErr) throw upErr;

          const { error: updErr } = await supabase
            .from('packing_lists')
            .update({
              po_number: item.parsed.po_number,
              factory_po_number: item.parsed.factory_po_number,
              color: item.parsed.color,
              qty: item.parsed.qty,
              ctns: item.parsed.ctns,
              nw: item.parsed.nw,
              gw: item.parsed.gw,
              cbm: item.parsed.cbm,
              size_breakdown: item.parsed.size_breakdown,
              file_name: item.file.name,
              file_path: newStoragePath,
              file_size: item.file.size,
              uploaded_at: new Date().toISOString(),
              updated_at: new Date().toISOString(),
            })
            .eq('id', item.existing.id);
          if (updErr) throw updErr;

          // Xoa file cu tren Storage sau khi ghi de thanh cong
          if (item.existing.file_path && item.existing.file_path !== newStoragePath) {
            await supabase.storage.from('packing-lists').remove([item.existing.file_path]);
          }
          okCount++;
        } catch {
          // skip
        }
      }
      setConflicts([]);
      showNotice('ok', `Đã ghi đè ${okCount}/${conflicts.length} Packing List trùng Factory PO.`);
      await fetchRows();
    } finally {
      setApplyingConflicts(false);
    }
  };

  const handleCancelConflicts = () => {
    setConflicts([]);
    showNotice('ok', 'Đã hủy bỏ ghi đè — giữ nguyên các Packing List hiện có trên hệ thống.');
  };

  const handleBackfillSizes = async () => {
    if (!hasPermission('packing_list', 'edit')) return;
    const targets = rows.filter(
      (r) => !r.size_breakdown || Object.keys(r.size_breakdown).length === 0
    );
    if (targets.length === 0) {
      showNotice('ok', 'Tất cả Packing List đã có đủ dữ liệu chi tiết Size.');
      return;
    }
    setBackfilling(true);
    let okCount = 0;
    try {
      for (const row of targets) {
        try {
          const { data, error } = await supabase.storage
            .from('packing-lists')
            .download(row.file_path);
          if (error || !data) continue;
          const buffer = await data.arrayBuffer();
          const parsed = await parsePackingListBuffer(buffer);
          if (Object.keys(parsed.size_breakdown).length === 0) continue;

          const { error: updErr } = await supabase
            .from('packing_lists')
            .update({
              size_breakdown: parsed.size_breakdown,
              updated_at: new Date().toISOString(),
            })
            .eq('id', row.id);
          if (updErr) { console.error(row.file_name, updErr); } else { okCount++; }
        } catch {
          // skip
        }
      }
      showNotice(okCount === targets.length ? 'ok' : 'err', `Đã quét bù chi tiết Size cho ${okCount}/${targets.length} file.`);
      await fetchRows();
    } finally {
      setBackfilling(false);
    }
  };
  const handleBulkDownload = async () => {
    if (!hasPermission('packing_list', 'export')) return;
    if (selectedRows.length === 0) return;
    setBusyAction(true);
    let okCount = 0;
    try {
      for (const row of selectedRows) {
        try {
          const { data, error } = await supabase.storage
            .from('packing-lists')
            .download(row.file_path);
          if (error || !data) continue;
          const url = URL.createObjectURL(data);
          const a = document.createElement('a');
          a.href = url;
          a.download = row.file_name;
          document.body.appendChild(a);
          a.click();
          a.remove();
          URL.revokeObjectURL(url);
          okCount++;
          await new Promise((r) => setTimeout(r, 250));
        } catch {
          // skip
        }
      }
      showNotice('ok', isEn ? `Downloaded ${okCount}/${selectedRows.length} file(s).` : `Đã tải về ${okCount}/${selectedRows.length} file.`);
    } finally {
      setBusyAction(false);
    }
  };

  const handleBulkToggleStatus = async () => {
    if (!hasPermission('packing_list', 'archive')) return;
    if (selectedRows.length === 0) return;
    const nextStatus = activeTab === 'active' ? 'archived' : 'active';
    setBusyAction(true);
    try {
      const ids = selectedRows.map((r) => r.id);
      const { error } = await supabase
        .from('packing_lists')
        .update({ status: nextStatus, updated_at: new Date().toISOString() })
        .in('id', ids);
      if (error) throw error;

      showNotice(
        'ok',
        nextStatus === 'archived'
          ? `Đã chuyển ${ids.length} file sang Lưu trữ.`
          : `Đã khôi phục ${ids.length} file về Đang theo dõi.`
      );
      await fetchRows();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Cập nhật trạng thái thất bại.';
      showNotice('err', msg);
    } finally {
      setBusyAction(false);
    }
  };

  const handleBulkDelete = async () => {
    if (!hasPermission('packing_list', 'delete')) return;
    if (selectedRows.length === 0) return;
    const ok = window.confirm(isEn ? `Permanently delete ${selectedRows.length} selected Packing List file(s)?` : `Xóa vĩnh viễn ${selectedRows.length} file Packing List đã chọn?`);
    if (!ok) return;
    setBusyAction(true);
    try {
      const paths = selectedRows.map((r) => r.file_path);
      const ids = selectedRows.map((r) => r.id);
      await supabase.storage.from('packing-lists').remove(paths);
      const { error } = await supabase.from('packing_lists').delete().in('id', ids);
      if (error) throw error;
      showNotice('ok', `Đã xóa ${ids.length} file Packing List.`);
      await fetchRows();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Xóa thất bại.';
      showNotice('err', msg);
    } finally {
      setBusyAction(false);
    }
  };

  const handleConvertPklDetails = async () => {
    if (!hasPermission('packing_list', 'export')) return;
    if (selectedRows.length === 0) return;
    setBusyAction(true);
    let okCount = 0;
    const errors: string[] = [];
    try {
      for (const row of selectedRows) {
        try {
          if (!row.file_path) throw new Error(`PO ${row.po_number || row.id}: thiếu đường dẫn file gốc`);
          const res = await fetch('/api/packing-list/export-details', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              storagePath: row.file_path,
              po_number: row.po_number || '',
            }),
          });
          if (!res.ok) {
            const errData = await res.json().catch(() => ({}));
            throw new Error(errData?.error || `HTTP ${res.status}`);
          }
          const blob = await res.blob();
          const url = URL.createObjectURL(blob);
          const a = document.createElement('a');
          a.href = url;
          const safePo = String(row.po_number || 'PO').replace(/[^a-zA-Z0-9_-]/g, '_');
          a.download = `PKL_Details_${safePo}.xlsx`;
          document.body.appendChild(a);
          a.click();
          a.remove();
          URL.revokeObjectURL(url);
          okCount++;
        } catch (err: unknown) {
          const msg = err instanceof Error ? err.message : 'Lỗi không xác định';
          errors.push(`${row.po_number || row.file_name || row.id}: ${msg}`);
        }
      }
      if (errors.length === 0) {
        showNotice('ok', isEn ? `Converted ${okCount}/${selectedRows.length} Packing Details file(s).` : `Đã convert ${okCount}/${selectedRows.length} file Packing Details.`);
      } else {
        showNotice('err', isEn ? `Converted ${okCount}/${selectedRows.length}. Errors: ${errors.join(' | ')}` : `Convert thành công ${okCount}/${selectedRows.length}. Lỗi: ${errors.join(' | ')}`);
      }
    } finally {
      setBusyAction(false);
    }
  };

  const openEditSelected = () => {
    if (selectedRows.length !== 1) return;
    const row = selectedRows[0];
    setEditingRow(row);
    setEditPo(row.po_number || '');
    setEditFactoryPo(row.factory_po_number || '');
    setEditColor(row.color || '');
    setEditQty(row.qty ? String(row.qty) : '');
    setEditCtns(row.ctns ? String(row.ctns) : '');
    setEditNw(row.nw ? String(row.nw) : '');
    setEditGw(row.gw ? String(row.gw) : '');
    setEditCbm(row.cbm ? String(row.cbm) : '');
    setEditNote(row.note || '');
  };

  const handleSaveEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!hasPermission('packing_list', 'edit')) return;
    e.preventDefault();
    if (!editingRow) return;
    setSavingEdit(true);
    try {
      const { error } = await supabase
        .from('packing_lists')
        .update({
          po_number: editPo.trim(),
          factory_po_number: editFactoryPo.trim(),
          color: editColor.trim(),
          qty: Number(editQty) || 0,
          ctns: Number(editCtns) || 0,
          nw: Number(editNw) || 0,
          gw: Number(editGw) || 0,
          cbm: Number(editCbm) || 0,
          note: editNote.trim(),
          updated_at: new Date().toISOString(),
        })
        .eq('id', editingRow.id);
      if (error) throw error;

      showNotice('ok', `Đã cập nhật "${editingRow.file_name}".`);
      setEditingRow(null);
      await fetchRows();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Cập nhật thất bại.';
      showNotice('err', msg);
    } finally {
      setSavingEdit(false);
    }
  };

  return (
    <div className="h-screen flex flex-col overflow-hidden bg-slate-50 text-slate-900">
      <div className="bg-slate-900 text-white shadow shrink-0 z-20">
        <div className="max-w-[70vw] mx-auto px-5 py-4 flex flex-wrap items-center justify-between gap-4">
          <div>
            <div className="flex items-center gap-3 text-xs text-slate-300 mb-1">
              <Link href="/" className="hover:text-white underline-offset-2 hover:underline">{isEn ? 'Home' : 'Trang chủ'}</Link>
              <span>/</span>
              <Link href="/load-plan" className="hover:text-white underline-offset-2 hover:underline">
                Load Plan
              </Link>
              <span>/</span>
              <span className="text-white font-medium">Packing List</span>
            </div>
            <h1 className="text-2xl font-bold tracking-wide">PACKING LIST</h1>
            <p className="text-sm text-slate-300">
              {isEn ? 'Read directly from Template sheet & download original Excel files' : 'Đọc dữ liệu trực tiếp từ sheet Template & tải về nguyên bản file Excel gốc'}
            </p>
          </div>
          {hasPermission('packing_list', 'create') && (

          <button
            onClick={() => setShowUpload(true)}
            className="bg-sky-500 hover:bg-sky-600 text-white font-semibold px-4 h-7.5 rounded-lg text-sm shadow transition cursor-pointer inline-flex items-center justify-center"
          >
            + Upload Packing List
          </button>
          )}
        </div>
      </div>

      <div className="flex-1 min-h-0 flex flex-col max-w-[96vw] w-full mx-auto px-5 py-4">
        {notice && (
          <div
            className={`fixed top-4 right-4 z-50 max-w-md px-4 py-3 rounded-lg text-sm font-medium border shadow-lg flex items-center gap-3 ${
              notice.type === 'ok'
                ? 'bg-sky-50 text-sky-800 border-sky-200'
                : 'bg-red-50 text-red-800 border-red-200'
            }`}
          >
            <span>{notice.text}</span>
            <button
              onClick={() => setNotice(null)}
              className="text-current opacity-60 hover:opacity-100 leading-none font-bold cursor-pointer"
              aria-label="Đóng thông báo"
            >
              ×
            </button>
          </div>
        )}

        <div className="flex-1 min-h-0 flex justify-center">
          <div className="inline-flex flex-col max-w-full min-h-0">
            <div className="flex flex-wrap items-center justify-between gap-3 mb-3">
              <div className="flex flex-wrap items-center gap-2">
                <button
                  onClick={() => handleTabChange('active')}
                  className={`px-4 py-2 rounded-lg text-sm font-semibold transition cursor-pointer ${
                    activeTab === 'active'
                      ? 'bg-slate-900 text-white'
                      : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  {isEn ? 'Active' : 'Đang theo dõi'} ({activeCount})
                </button>
                <button
                  onClick={() => handleTabChange('archived')}
                  className={`px-4 py-2 rounded-lg text-sm font-semibold transition cursor-pointer ${
                    activeTab === 'archived'
                      ? 'bg-slate-900 text-white'
                      : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  {isEn ? 'Archived' : 'Lưu trữ'} ({archivedCount})
                </button>

                {selectedRows.length > 0 && (
                  <div className="flex items-center gap-2 ml-1 pl-3 border-l border-slate-300">
                    <span className="text-xs font-semibold text-slate-700">
                      {isEn ? 'Selected' : 'Đã chọn'} {selectedRows.length}:
                    </span>
                    <button
                      onClick={() => setPreviewOpen(true)}
                      disabled={busyAction}
                      className="px-3 h-7 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold disabled:opacity-60 cursor-pointer inline-flex items-center justify-center"
                    >
                      {isEn ? 'Preview' : 'Xem trước'} ({selectedRows.length})
                    </button>
                    {hasPermission('packing_list', 'export') && (
                    <button
                      onClick={handleBulkDownload}
                      disabled={busyAction}
                      className="px-3 h-7 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-normal not-italic disabled:opacity-60 cursor-pointer inline-flex items-center justify-center"
                    >
                      {isEn ? 'Download' : 'Tải về'} ({selectedRows.length})
                    </button>
                    )}
                    {hasPermission('packing_list', 'export') && (
                    <button
                      type="button"
                      onClick={handleConvertPklDetails}
                      disabled={busyAction}
                      className="px-2.5 py-1 text-xs font-medium rounded bg-sky-700 text-white hover:bg-sky-800 disabled:opacity-50"
                      title={isEn ? 'Convert selected Packing Lists to Packing Details using Excel template' : 'Chuyển đổi Packing List đã chọn sang file Packing Details theo template'}
                    >
                      {isEn ? 'Convert PKL Details' : 'Xuất PKL chi tiết'} ({selectedRows.length})
                    </button>
                    )}
                    {hasPermission('packing_list', 'archive') && (
                    <button
                      onClick={handleBulkToggleStatus}
                      disabled={busyAction}
                      className="px-3 h-7 rounded-lg bg-amber-100 hover:bg-amber-200 text-amber-800 text-xs font-normal not-italic disabled:opacity-60 cursor-pointer inline-flex items-center justify-center"
                    >
                      {activeTab === 'active' ? (isEn ? 'Archive' : 'Lưu trữ') : (isEn ? 'Restore' : 'Khôi phục')}
                    </button>
                    )}
                    {hasPermission('packing_list', 'delete') && (
                    <button
                      onClick={handleBulkDelete}
                      disabled={busyAction}
                      className="px-3 h-7 rounded-lg bg-red-100 hover:bg-red-200 text-red-700 text-xs font-normal not-italic disabled:opacity-60 cursor-pointer inline-flex items-center justify-center"
                    >{isEn ? 'Delete' : 'Xóa'}</button>
                    )}
                    <button
                      onClick={() => setSelectedIds([])}
                      className="px-2 py-1.5 text-xs text-slate-500 hover:text-slate-800 cursor-pointer"
                    >{isEn ? 'Clear' : 'Bỏ chọn'}</button>
                  </div>
                )}
              </div>

              <div className="relative w-full sm:w-72">
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder={isEn ? 'Search PO or paste PO list...' : 'Tìm PO hoặc dán list PO...'}
                className="w-full pl-3.5 pr-8 h-7 rounded-lg border border-slate-300 bg-white text-sm focus:outline-none focus:ring-2 focus:ring-slate-900 inline-flex items-center justify-center"
              />
                {search && (
                  <button
                    type="button"
                    onClick={() => setSearch('')}
                    title="Clear search"
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 text-sm font-bold leading-none px-1"
                  >
                    ×
                  </button>
                )}
              </div>
            </div>

            <p className="text-[11px] text-slate-500 mb-2">
              {isEn ? 'Click or drag / Shift+Click to select cells & columns (including headers), then press Ctrl+C to copy directly into Excel.' : 'Click chọn ô hoặc kéo chuột / Shift+Click để bôi đen vùng ô & cột (kể cả tiêu đề), sau đó nhấn Ctrl+C để copy dán thẳng vào Excel.'}
            </p>

            <div className="w-full flex-1 min-h-0 bg-white border border-slate-200 rounded-xl shadow-sm overflow-auto">
              <table className="w-full min-w-max text-xs text-left border-collapse table-auto">
                <thead>
                  <tr className="bg-slate-800 text-white text-[11px] uppercase leading-tight sticky top-0 z-10 shadow-sm">
                    <th className="px-1.5 py-2.5 text-center align-middle border border-slate-700" style={{ width: '32pt' }}>
                      <input
                        type="checkbox"
                        checked={allFilteredSelected}
                        onChange={toggleSelectAll}
                        className="w-3.5 h-3.5 accent-sky-500 cursor-pointer"
                      />
                    </th>
                    {PKL_COLUMNS.map((col, cIdx) => {
                      const selected = isCellSelected(-1, cIdx);
                      const active = isCellActive(-1, cIdx);
                      const w = col.key === 'note' ? undefined : `${colWidths[col.key]}pt`;
                      return (
                        <th
                          key={col.key}
                          onMouseDown={(e) => handleCellMouseDown(-1, cIdx, e)}
                          onMouseEnter={() => handleCellMouseEnter(-1, cIdx)}
                          style={col.key === 'note' ? { minWidth: '180px' } : col.key === 'factory_po_number' ? { width: '130px', minWidth: '130px', maxWidth: '130px' } : { minWidth: Math.max(col.label.length * 8 + 28, 56) }}
                          className={`px-3 py-2.5 text-center align-middle whitespace-nowrap border border-slate-700 select-none cursor-cell transition-colors ${
                            col.key === 'note' ? 'w-auto min-w-[60pt]' : ''
                          } ${selected ? 'bg-blue-600 text-white' : ''} ${
                            active ? 'ring-2 ring-inset ring-sky-300' : ''
                          }`}
                        >
                          {col.key === 'stt' ? (isEn ? 'NO.' : 'STT') : col.key === 'file_name' ? (isEn ? 'FILE NAME' : 'TÊN FILE') : col.label}
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody>
                  {loading ? (
                    <tr>
                      <td colSpan={17} className="px-4 py-10 text-center text-slate-500">
                        Đang tải dữ liệu...
                      </td>
                    </tr>
                  ) : filteredRows.length === 0 ? (
                    <tr>
                      <td colSpan={17} className="px-4 py-10 text-center text-slate-500">
                        Chưa có file Packing List nào phù hợp trong mục{' '}
                        <strong>{activeTab === 'active' ? 'Đang theo dõi' : 'Lưu trữ'}</strong>.
                      </td>
                    </tr>
                  ) : (
                    filteredRows.map((row, rIdx) => {
                      const isRowChecked = selectedIds.includes(row.id);
                      return (
                        <tr
                          key={row.id}
                          className={`transition ${isRowChecked ? 'bg-sky-50/70' : 'hover:bg-slate-50'}`}
                        >
                          <td className="px-1.5 py-2 text-center border border-slate-200">
                            <input
                              type="checkbox"
                              checked={isRowChecked}
                              onChange={() => toggleSelectOne(row.id)}
                              className="w-3.5 h-3.5 accent-sky-500 cursor-pointer"
                            />
                          </td>
                          {PKL_COLUMNS.map((col, cIdx) => {
                            const selected = isCellSelected(rIdx, cIdx);
                            const active = isCellActive(rIdx, cIdx);
                            const val = getDisplayValue(row, rIdx, col.key);
                            return (
                              <td
                                key={col.key}
                                onMouseDown={(e) => handleCellMouseDown(rIdx, cIdx, e)}
                                onMouseEnter={() => handleCellMouseEnter(rIdx, cIdx)}
                                className={`px-1.5 py-2 border border-slate-200 select-none cursor-cell transition-colors ${
                                  col.key === 'note' ? 'whitespace-normal break-words' : 'whitespace-nowrap'
                                } ${col.align} ${selected ? 'bg-blue-100 text-slate-900' : ''} ${
                                  active ? 'ring-2 ring-inset ring-blue-500' : ''
                                }`}
                              >
                                {val}
                              </td>
                            );
                          })}
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>

      {/* Modal Upload */}
      {showUpload && (
        <div className="fixed inset-0 bg-black/40 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-xl shadow-xl w-full max-w-lg p-6">
            <h2 className="text-lg font-bold mb-1">Upload Packing List</h2>
            <p className="text-xs text-slate-500 mb-4">
              Chọn 1 hoặc nhiều file Excel (.xlsx). Dữ liệu được đọc trực tiếp từ bảng Summary (cột TOTAL &amp; chi tiết Size) trong sheet <strong>Template</strong>.
            </p>
            <form onSubmit={handleUpload} className="space-y-4">
              <div>
                <input
                  ref={fileInputRef}
                  type="file"
                  multiple
                  accept=".xlsx,.xls,.xlsm"
                  onChange={handleFileChange}
                  required
                  className="w-full text-sm border border-slate-300 rounded-lg p-2.5 cursor-pointer"
                />
              </div>

              {selectedFiles.length > 0 && (
                <div className="bg-slate-50 border border-slate-200 rounded-lg p-3 max-h-48 overflow-y-auto">
                  <div className="text-xs font-semibold text-slate-700 mb-1.5">
                    Đã chọn {selectedFiles.length} file:
                  </div>
                  <ul className="space-y-1 text-xs text-slate-600">
                    {selectedFiles.map((f, idx) => (
                      <li key={`${f.name}-${idx}`} className="truncate">
                        {idx + 1}. {f.name}
                      </li>
                    ))}
                  </ul>
                </div>
              )}

              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={resetUploadModal}
                  className="px-4 h-7 rounded-lg border border-slate-300 text-sm font-normal not-italic hover:bg-slate-100 cursor-pointer inline-flex items-center justify-center"
                >
                  Hủy
                </button>
                <button
                  type="submit"
                  disabled={uploading || selectedFiles.length === 0}
                  className="px-4 h-7 rounded-lg bg-sky-600 hover:bg-sky-700 text-white text-sm font-normal not-italic disabled:opacity-60 cursor-pointer inline-flex items-center justify-center"
                >
                  {uploading ? 'Đang đọc & đối chiếu...' : `Tải lên (${selectedFiles.length})`}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Modal Xac nhan trung Factory PO (SAME / DIFF) */}
      {conflicts.length > 0 && (
        <div className="fixed inset-0 bg-black/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-xl shadow-2xl w-full max-w-2xl p-6 max-h-[85vh] overflow-y-auto">
            <h2 className="text-lg font-bold text-slate-900 mb-1">
              Phát hiện {conflicts.length} Packing List trùng Factory PO
            </h2>
            <p className="text-xs text-slate-500 mb-4">
              Kiểm tra chi tiết khác biệt bên dưới. Bấm <strong>Xác nhận ghi đè</strong> để thay bằng file mới, hoặc <strong>Hủy bỏ</strong> để giữ nguyên dữ liệu cũ.
            </p>

            <div className="space-y-3 mb-5">
              {conflicts.map((item, idx) => (
                <div
                  key={`${item.existing.id}-${idx}`}
                  className={`border rounded-lg p-3.5 ${
                    item.status === 'SAME'
                      ? 'bg-sky-50/50 border-sky-200'
                      : 'bg-amber-50/50 border-amber-200'
                  }`}
                >
                  <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
                    <div className="text-sm font-bold text-slate-900">
                      Factory PO: {item.parsed.factory_po_number}
                      <span className="ml-2 text-xs font-normal text-slate-600">
                        ({item.file.name})
                      </span>
                    </div>
                    <span
                      className={`px-2 py-0.5 rounded text-[11px] font-bold uppercase ${
                        item.status === 'SAME'
                          ? 'bg-sky-600 text-white'
                          : 'bg-amber-500 text-white'
                      }`}
                    >
                      {item.status === 'SAME' ? 'SAME' : 'DIFF'}
                    </span>
                  </div>

                  {item.status === 'SAME' ? (
                    <p className="text-xs text-sky-800">
                      Tất cả thông tin (PO, Color, QTY, CTNS, N.W, G.W, CBM và chi tiết từng size) đều trùng khớp hoàn toàn với Packing List hiện có trên hệ thống.
                    </p>
                  ) : (
                    <div className="bg-white border border-amber-200 rounded overflow-hidden">
                      <table className="w-full text-xs">
                        <thead>
                          <tr className="bg-amber-100/70 text-amber-900">
                            <th className="px-2.5 py-1.5 text-left font-semibold">Trường / Size</th>
                            <th className="px-2.5 py-1.5 text-right font-semibold">Trên hệ thống (Cũ)</th>
                            <th className="px-2.5 py-1.5 text-right font-semibold">File mới</th>
                          </tr>
                        </thead>
                        <tbody>
                          {item.diffs.map((d, dIdx) => (
                            <tr key={dIdx} className="border-t border-amber-100">
                              <td className="px-2.5 py-1 font-medium text-slate-800">{d.field}</td>
                              <td className="px-2.5 py-1 text-right text-slate-500 line-through">{d.oldVal}</td>
                              <td className="px-2.5 py-1 text-right font-semibold text-amber-700">{d.newVal}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              ))}
            </div>

            <div className="flex justify-end gap-2 pt-2 border-t border-slate-200">
              <button
                type="button"
                onClick={handleCancelConflicts}
                disabled={applyingConflicts}
                className="px-4 h-7 rounded-lg border border-slate-300 text-sm font-normal not-italic hover:bg-slate-100 cursor-pointer inline-flex items-center justify-center"
              >
                Hủy bỏ
              </button>
              <button
                type="button"
                onClick={handleConfirmOverwriteAll}
                disabled={applyingConflicts}
                className="px-4 h-7 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-sm font-normal not-italic disabled:opacity-60 cursor-pointer inline-flex items-center justify-center"
              >
                {applyingConflicts ? 'Đang ghi đè...' : `Xác nhận ghi đè (${conflicts.length})`}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Edit */}

      {previewOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4">
          <div className="w-fit min-w-[680px] max-w-[95vw] rounded-xl bg-white shadow-xl border border-slate-200 overflow-hidden flex flex-col max-h-[90vh]">
            <div className="flex items-center justify-between px-5 py-4 border-b border-slate-200 bg-slate-50">
              <div>
                <h3 className="text-base font-semibold text-slate-900">Preview Packing List ({selectedRows.length} PO)</h3>
                <p className="text-xs text-slate-600 mt-0.5">{isEn ? 'Quickly verify PO info & size breakdown before downloading' : 'Kiểm tra nhanh thông tin & chi tiết size trước khi tải xuống'}</p>
              </div>
              <button
                onClick={() => setPreviewOpen(false)}
                className="text-slate-400 hover:text-slate-700 text-xl leading-none cursor-pointer px-2"
              >
                ×
              </button>
            </div>
            <div className="overflow-auto flex-1 p-4 space-y-3">
              {selectedRows.map((row) => {
                const tableData = previewTables[row.id];
                const sizes = (row.size_breakdown && typeof row.size_breakdown === 'object'
                  ? Object.entries(row.size_breakdown)
                  : []) as Array<[string, number]>;
                return (
                  <div key={row.id} className="rounded-lg border border-slate-200 overflow-hidden">
                    <div className="flex flex-wrap items-center justify-between gap-2 px-3 py-2 bg-slate-50 border-b border-slate-200 text-xs">
                      <div className="flex items-center gap-2">
                        <span className="font-bold text-slate-900">{row.factory_po_number || row.po_number}</span>
                        <span className="text-slate-500">{row.file_name}</span>
                      </div>
                      <div className="flex items-center gap-3 text-slate-700">
                        <span>Qty: <strong>{row.qty ?? '-'}</strong></span>
                        <span>CTNS: <strong>{row.ctns ?? '-'}</strong></span>
                        <span>N.W: <strong>{row.nw ?? '-'}</strong></span>
                        <span>G.W: <strong>{row.gw ?? '-'}</strong></span>
                        <span>CBM: <strong>{row.cbm ?? '-'}</strong></span>
                      </div>
                    </div>
                    <div className="p-2 overflow-x-auto bg-white">
                      {tableData === 'loading' || !tableData ? (
                        <div className="py-6 text-center text-xs text-slate-500">Đang tải bảng Summary từ file Excel gốc...</div>
                      ) : Array.isArray(tableData) ? (
                        <table className="border-collapse text-[10px] w-auto mx-auto">
                          <tbody>
                            {tableData.map((rCells, rIdx) => (
                              <tr key={rIdx}>
                                {rCells.map((cell, cIdx) => (
                                  <td
                                    key={cIdx}
                                    colSpan={cell.colSpan}
                                    rowSpan={cell.rowSpan}
                                    style={{
                                      backgroundColor: cell.bg || undefined,
                                      color: cell.color || undefined,
                                      fontWeight: cell.bold ? 700 : 400,
                                      fontStyle: cell.italic ? 'italic' : 'normal',
                                      textAlign: cell.align || 'center',
                                      width: cell.isSizeCol ? '38px' : cell.isTotalCol ? '48px' : undefined,
                                      minWidth: cell.isSizeCol ? '38px' : cell.isTotalCol ? '48px' : undefined,
                                      maxWidth: cell.isSizeCol ? '38px' : cell.isTotalCol ? '48px' : undefined,
                                    }}
                                    className="border border-slate-300 px-[3px] py-0.5 whitespace-nowrap"
                                  >
                                    {/^0(\.0+)?$/.test((cell.text || '').trim()) ? '' : cell.text}
                                  </td>
                                ))}
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      ) : (
                        <table className="border-collapse text-xs">
                          <tbody>
                            <tr>
                              <th className="border border-slate-200 bg-slate-50 px-2 py-1 text-left">Size</th>
                              {sizes.map(([sz]) => (
                                <th key={sz} className="border border-slate-200 bg-slate-50 px-2 py-1">{sz}</th>
                              ))}
                            </tr>
                            <tr>
                              <td className="border border-slate-200 bg-slate-50 px-2 py-1 font-medium">Qty</td>
                              {sizes.map(([sz, q]) => (
                                <td key={sz} className="border border-slate-200 px-2 py-1 text-center">{q}</td>
                              ))}
                            </tr>
                          </tbody>
                        </table>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
            <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-slate-200 bg-slate-50">
              <button
                onClick={() => setPreviewOpen(false)}
                className="px-4 h-7 rounded-lg border border-slate-300 bg-white text-sm font-medium text-slate-700 hover:bg-slate-100 cursor-pointer inline-flex items-center justify-center"
              >
                Đóng
              </button>
              <button
                onClick={async () => {
                  setPreviewOpen(false);
                  await handleBulkDownload();
                }}
                disabled={busyAction}
                className="px-4 h-7 rounded-lg bg-blue-600 text-white text-sm font-medium hover:bg-blue-700 disabled:opacity-50 cursor-pointer inline-flex items-center justify-center"
              >
                {isEn ? 'Download' : 'Tải về'} ({selectedRows.length})
              </button>
            </div>
          </div>
        </div>
      )}    </div>
  );
}