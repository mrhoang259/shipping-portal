'use client';
import { useAuth } from '@/components/AuthProvider';
import PdfWakeupModal, { type PdfWakeupNotice } from '@/components/PdfWakeupModal';
import PdfBatchProgressModal, { type PdfBatchProgress } from '@/components/PdfBatchProgressModal';

import { normalizeLoadPlanRow } from '@/lib/rowAdapters';
import { useLanguage } from '@/components/LanguageProvider';
import React, { useEffect, useState, useMemo, useRef, useCallback } from 'react';
import ExcelJS from 'exceljs';
import { supabase } from '@/lib/supabase';
import {
  downloadSingleShippingDoc,
  normalizeShipmentMethod,
  numberToWordsUSD,
  ShippingDocRecord,
  ShippingDocInvoiceItem,
  ShippingDocPackingBlock,
  ShippingDocPackingRow,
} from '@/lib/shippingDocsExcel';

interface CustomerRow {
  id?: string;
  shipment_method: string;
  destination_country: string;
  warehouse_code: string;
  port_of_discharge: string;
  consignee_name: string;
  ship_to: string;
  notify_party: string;
  updated_date?: string;
}

interface SavedDocRow extends ShippingDocRecord {
  id: string;
  quantity_prs: number;
  total_amount: number;
  ctns: number;
  nw_kgs: number;
  gw_kgs: number;
  cbm: number;
  created_at: string;
}

interface CellPos {
  r: number;
  c: number;
}

interface LoadPlanInvoiceGroup {
  invoice_no: string;
  buyer: string;
  invoice_date: string;
  warehouse_code: string;
  shipment_method: string;
  vessel_flight_no: string;
  vessel_flight_etd: string;
  place_of_delivery: string;
  quantity_prs: number;
  total_amount: number;
  po_count: number;
  rows: Record<string, any>[];
}

function detectBuyer(row: Record<string, any>, invNo: string): string {
  const fromCol = pickStr(row, 'buyer', 'brand', 'customer', 'customer_name');
  if (fromCol) return fromCol.toUpperCase();
  const upper = invNo.toUpperCase();
  if (upper.startsWith('ON-') || upper.startsWith('ON')) return 'ON';
  if (upper.startsWith('ASP')) return 'ASP';
  const m = upper.match(/^([A-Z]{2,5})[-_\d]/);
  return m ? m[1] : 'OTHER';
}

const CUSTOMER_COLS: Array<{ key: keyof CustomerRow; label: string }> = [
  { key: 'shipment_method', label: 'Shipment method' },
  { key: 'destination_country', label: 'Destination Country' },
  { key: 'warehouse_code', label: 'Warehouse code' },
  { key: 'port_of_discharge', label: 'Port of discharge' },
  { key: 'consignee_name', label: 'Consignee name' },
  { key: 'ship_to', label: 'Ship to' },
  { key: 'notify_party', label: 'Notify Party' },
  { key: 'updated_date', label: 'Updated date' },
];

const emptyCustomer = (): CustomerRow => ({
  shipment_method: 'Ocean & Air',
  destination_country: '',
  warehouse_code: '',
  port_of_discharge: '',
  consignee_name: '',
  ship_to: '',
  notify_party: '',
  updated_date: new Date().toISOString().slice(0, 10),
});

function pickStr(obj: Record<string, any>, ...keys: string[]): string {
  for (const k of keys) {
    const v = obj[k];
    if (v !== undefined && v !== null && String(v).trim() !== '') {
      return String(v).trim();
    }
  }
  return '';
}

function pickNum(obj: Record<string, any>, ...keys: string[]): number {
  for (const k of keys) {
    const v = obj[k];
    if (v !== undefined && v !== null && v !== '') {
      const n = Number(String(v).replace(/,/g, '').trim());
      if (!Number.isNaN(n)) return n;
    }
  }
  return 0;
}

async function parseGeneralSheetFromStorage(
  filePath: string
): Promise<{
  rows: ShippingDocPackingRow[];
  totalCtns: number;
  totalNW: number;
  totalGW: number;
  totalCBM: number;
} | null> {
  if (!filePath) return null;
  const { data, error } = await supabase.storage.from('packing-lists').download(filePath);
  if (error || !data) return null;

  const buf = await data.arrayBuffer();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);

  const wsGen =
    wb.getWorksheet('General') ||
    wb.worksheets.find((s) => s.name.trim().toLowerCase() === 'general');
  if (!wsGen) return null;

  // Chi doc gia tri o goc (master) neu o bi merge de tranh nhan doi so thung / trong luong / volume
  const isMergedSlave = (r: number, col: string) => {
    const cell = wsGen.getCell(`${col}${r}`);
    return Boolean(cell.isMerged && cell.master && cell.master.address !== cell.address);
  };
  const cellNum = (r: number, col: string, skipSlave = false) => {
    if (skipSlave && isMergedSlave(r, col)) return 0;
    const v = wsGen.getCell(`${col}${r}`).value;
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'object' && 'result' in v) return Number((v as any).result) || 0;
    return Number(String(v).replace(/,/g, '').trim()) || 0;
  };
  const cellVal = (r: number, col: string, skipSlave = false) => {
    if (skipSlave && isMergedSlave(r, col)) return '';
    const v = wsGen.getCell(`${col}${r}`).value;
    if (v === null || v === undefined) return '';
    if (typeof v === 'object' && 'result' in v) return String((v as any).result ?? '').trim();
    return String(v).trim();
  };

  // Dong 1 trong sheet General la dong tong (F1=Ctns, K1=Total NW, N1=Total GW, P1=Volume)
  let totalCtns = cellNum(1, 'F');
  let totalNW = cellNum(1, 'K');
  let totalGW = cellNum(1, 'N');
  let totalCBM = cellNum(1, 'P');

  // Do dong header L(cm), W(cm), H(cm) tren sheet General (mac dinh Q, R, S hoac L, M, N)
  let colL = 'Q';
  let colW = 'R';
  let colH = 'S';
  for (let r = 1; r <= Math.min(5, wsGen.rowCount); r++) {
    wsGen.getRow(r).eachCell((cell, colNumber) => {
      const txt = String(
        typeof cell.value === 'object' && cell.value && 'result' in cell.value
          ? (cell.value as any).result ?? ''
          : cell.value ?? ''
      )
        .trim()
        .toLowerCase();
      const letter = wsGen.getColumn(colNumber).letter;
      if (txt.startsWith('l(cm)') || txt === 'l' || txt === 'length') colL = letter;
      else if (txt.startsWith('w(cm)') || txt === 'w' || txt === 'width') colW = letter;
      else if (txt.startsWith('h(cm)') || txt === 'h' || txt === 'height') colH = letter;
    });
  }

  const rows: ShippingDocPackingRow[] = [];
  for (let r = 3; r <= wsGen.rowCount; r++) {
    const size = cellVal(r, 'D');
    const firstCtn = cellVal(r, 'A', true);
    const lastCtn = cellVal(r, 'B', true);
    const ctns = cellNum(r, 'F', true);
    const pairs = cellNum(r, 'H');
    const nw = cellNum(r, 'J', true);
    const tNw = cellNum(r, 'K', true);
    const gw = cellNum(r, 'M', true);
    const tGw = cellNum(r, 'N', true);
    const vol = cellNum(r, 'P', true);
    const lenCm = cellVal(r, 'Q', true);
    const widCm = cellVal(r, 'R', true);
    const heiCm = cellVal(r, 'S', true);

    if (!size && !firstCtn && !lastCtn && ctns === 0 && pairs === 0) continue;

    rows.push({
      first_carton: firstCtn,
      last_carton: lastCtn,
      size,
      no_of_carton: ctns,
      quantity_pair: pairs,
      nw_kgs: nw,
      total_nw_kgs: tNw,
      gw_kgs: gw,
      total_gw_kgs: tGw,
      volume_cbm: vol,
      length_cm: lenCm,
      width_cm: widCm,
      height_cm: heiCm,
    });
  }

  if (rows.length > 0) {
    if (!totalCtns) totalCtns = rows.reduce((s, x) => s + Number(x.no_of_carton || 0), 0);
    if (!totalNW) totalNW = rows.reduce((s, x) => s + Number(x.total_nw_kgs || 0), 0);
    if (!totalGW) totalGW = rows.reduce((s, x) => s + Number(x.total_gw_kgs || 0), 0);
    if (!totalCBM) totalCBM = rows.reduce((s, x) => s + Number(x.volume_cbm || 0), 0);
  }

  return { rows, totalCtns, totalNW, totalGW, totalCBM };
}
function pickStrFlexible(obj: Record<string, any>, ...candidates: string[]): string {
  if (!obj) return '';
  for (const k of candidates) {
    const v = obj[k];
    if (v !== undefined && v !== null && String(v).trim() !== '') return String(v).trim();
  }
  const norm = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, '');
  const map = new Map<string, any>();
  for (const [k, v] of Object.entries(obj)) {
    if (v !== undefined && v !== null && String(v).trim() !== '') {
      map.set(norm(k), v);
    }
  }
  for (const c of candidates) {
    const hit = map.get(norm(c));
    if (hit !== undefined) return String(hit).trim();
  }
  return '';
}
export default function ShippingDocumentsPage() {
  const [pdfNotice, setPdfNotice] = useState<PdfWakeupNotice | null>(null);
  const [pdfBatchProgress, setPdfBatchProgress] = useState<PdfBatchProgress | null>(null);
  const { hasPermission } = useAuth();
  const [activeTab, setActiveTab] = useState<'docs' | 'customers'>('docs');

  // Saved shipping docs state
  const [docs, setDocs] = useState<SavedDocRow[]>([]);
  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const [loadingDocs, setLoadingDocs] = useState(false);

  // Customer data state
  const [customers, setCustomers] = useState<CustomerRow[]>([]);
  const [customerSearch, setCustomerSearch] = useState('');
  const [showAddCustomer, setShowAddCustomer] = useState(false);
  const [editingCustomerId, setEditingCustomerId] = useState<string | null>(null);
  const [importingCustomers, setImportingCustomers] = useState(false);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [newCustomer, setNewCustomer] = useState<CustomerRow>(emptyCustomer());

  // Excel-like cell selection state for Customer data
  const [selStart, setSelStart] = useState<CellPos | null>(null);
  const [selEnd, setSelEnd] = useState<CellPos | null>(null);
  const [isSelecting, setIsSelecting] = useState(false);
  const [copyToast, setCopyToast] = useState('');

  // Create modal state (Single / Batch Invoice from Supabase)
  const [showCreateModal, setShowCreateModal] = useState(false);
  const [createMode, setCreateMode] = useState<'single' | 'batch'>('single');
  const [loadingLoadPlan, setLoadingLoadPlan] = useState(false);
  const [invoiceGroups, setInvoiceGroups] = useState<LoadPlanInvoiceGroup[]>([]);
  const [packingListRows, setPackingListRows] = useState<Record<string, any>[]>([]);
  const [selectedSingleInv, setSelectedSingleInv] = useState('');
  const [selectedBatchInvs, setSelectedBatchInvs] = useState<string[]>([]);
  const [batchSearch, setBatchSearch] = useState('');
  const [selectedBuyers, setSelectedBuyers] = useState<string[]>(['ON']);
  const [savingDoc, setSavingDoc] = useState(false);
  const [showShipped, setShowShipped] = useState(false);
  const [shippedInvoiceSet, setShippedInvoiceSet] = useState<string[]>([]);
  const { locale } = useLanguage();
  const isVi = locale === 'vi';
  const [previewDoc, setPreviewDoc] = useState<SavedDocRow | null>(null);
  const [deleteTargetDoc, setDeleteTargetDoc] = useState<SavedDocRow | null>(null);
  const [deleteReason, setDeleteReason] = useState('');
  const [deletingDoc, setDeletingDoc] = useState(false);
  const [previewTab, setPreviewTab] = useState<'invoice' | 'packing'>('invoice');
  const [docSearch, setDocSearch] = useState('');
  const [showPdfModal, setShowPdfModal] = useState(false);
  const [pdfIncludeSignature, setPdfIncludeSignature] = useState(false);

  const loadDocs = async () => {
    setLoadingDocs(true);
    const { data, error } = await supabase
      .from('shipping_documents')
      .select('*')
      .order('invoice_no', { ascending: false });
    if (!error && data) { const { data: lpS } = await supabase.from('load_plan_state').select('rows').eq('id', 'main').single(); const lpArr = Array.isArray(lpS?.rows) ? lpS.rows : []; const enriched = data.map((d: any) => { if (d.invoice_date) return d; const m = lpArr.find((r: any) => String(r?.invoice_no || r?.invoice_number || '').trim().toUpperCase() === String(d.invoice_no || '').trim().toUpperCase()); return m?.invoice_date ? { ...d, invoice_date: String(m.invoice_date).slice(0, 10) } : d; }); setDocs(enriched as SavedDocRow[]); }
    setLoadingDocs(false);
  };

  const loadCustomers = async () => {
    const { data, error } = await supabase
      .from('shipping_customers')
      .select('*')
      .order('warehouse_code', { ascending: true });
    if (!error && data) setCustomers(data as CustomerRow[]);
  };

  const loadSourcesForCreate = async () => {
    setLoadingLoadPlan(true);
    try {
      const [{ data: ssData, error: ssErr }, { data: plData }, { data: lpData }] = await Promise.all([
        supabase.from('shipping_summary').select('*'),
        supabase.from('packing_lists').select('*'),
        supabase.from('load_plan_state').select('rows').eq('id', 'main').single(),
      ]);
      if (ssErr) throw ssErr;

      setPackingListRows(plData ?? []);

      // Lay danh sach Invoice co shipment_status = SHIPPED tu load_plan_state
      const shippedInvoices = new Set<string>();
      const lpInfoMap = new Map<string, Record<string, any>>();
      const lpRows = Array.isArray(lpData?.rows) ? lpData.rows : [];
      for (const lr of lpRows) {
        const normLr = normalizeLoadPlanRow(lr);
        const lpInv = normLr.invoice_no.toUpperCase();
        const lpStatus = String(lr?.shipment_status ?? '').trim().toLowerCase();
        if (lpInv && !lpInfoMap.has(lpInv)) {
          lpInfoMap.set(lpInv, { ...lr, vessel_flight_no: normLr.vessel_flight_no, vessel_flight_etd: normLr.vessel_flight_etd, place_of_delivery: normLr.place_of_delivery });
        }
        if (lpInv && lpStatus === 'shipped') {
          shippedInvoices.add(lpInv);
        }
      }

      setShippedInvoiceSet(Array.from(shippedInvoices));

      const { data: createdDocs } = await supabase
        .from('shipping_documents')
        .select('invoice_no');
      const createdInvSet = new Set(
        (createdDocs ?? [])
          .map((d: any) => String(d?.invoice_no || '').trim().toUpperCase())
          .filter(Boolean)
      );

      const map = new Map<string, LoadPlanInvoiceGroup>();
      for (const row of ssData ?? []) {
        const invNo = pickStr(row, 'invoice_no', 'invoice_no', 'inv_no', 'invoice');
        if (!invNo || createdInvSet.has(invNo.toUpperCase())) continue;
        const qty = pickNum(row, 'quantity', 'qty', 'quantity_prs', 'order_qty', 'quantity_prs');
        const price = pickNum(row, 'unit_price', 'price', 'fob_price', 'unit_price_usd');
        const amount = pickNum(row, 'amount', 'total_amount', 'amount_usd') || qty * price;

        if (!map.has(invNo)) {
          map.set(invNo, {
            invoice_no: invNo,
            buyer: detectBuyer(row, invNo),
            invoice_date: pickStr(row, 'invoice_date', 'inv_date', 'ex_factory_date', 'etd'),
            warehouse_code: pickStr(row, 'warehouse_code', 'warehouse', 'wh_code'),
            shipment_method: normalizeShipmentMethod(
              pickStr(row, 'shipment_method', 'mos', 'shipping_mode', 'mode', 'ship_mode')
            ),
            vessel_flight_no: pickStrFlexible(lpInfoMap.get(invNo.toUpperCase()) || {}, 'vessel_flight_no', 'vessel_or_flight_no', 'Vessel or Flight no.', 'vessel_no', 'flight_no', 'vessel'),
            vessel_flight_etd: pickStrFlexible(lpInfoMap.get(invNo.toUpperCase()) || {}, 'vessel_flight_etd', 'vessel_or_flight_etd', 'Vessel or Flight ETD', 'vessel_etd', 'etd'),
            place_of_delivery: pickStrFlexible(lpInfoMap.get(invNo.toUpperCase()) || {}, 'place_of_delivery', 'Place of Delivery'),
            quantity_prs: 0,
            total_amount: 0,
            po_count: 0,
            rows: [],
          });
        }
        const g = map.get(invNo)!;
        g.quantity_prs += qty;
        g.total_amount += amount;
        g.po_count += 1;
        g.rows.push(row);
      }

      const sorted = Array.from(map.values()).sort((a, b) =>
        a.invoice_no.localeCompare(b.invoice_no)
      );
      setInvoiceGroups(sorted);
      if (sorted.length > 0 && !selectedSingleInv) {
        setSelectedSingleInv(sorted[0].invoice_no);
      }
    } catch (err: any) {
      alert('Không thể đọc dữ liệu Load Plan từ Supabase: ' + (err?.message || String(err)));
    } finally {
      setLoadingLoadPlan(false);
    }
  };

  useEffect(() => {
    loadDocs();
    loadCustomers();
  }, []);

  const openCreateModal = () => {
    setShowCreateModal(true);
    setSelectedBatchInvs([]);
    setBatchSearch('');
    loadSourcesForCreate();
  };

  const filteredCustomers = useMemo(() => {
    const q = customerSearch.trim().toLowerCase();
    if (!q) return customers;
    return customers.filter(
      (c) =>
        (c.warehouse_code || '').toLowerCase().includes(q) ||
        (c.destination_country || '').toLowerCase().includes(q) ||
        (c.consignee_name || '').toLowerCase().includes(q) ||
        (c.notify_party || '').toLowerCase().includes(q) ||
        (c.shipment_method || '').toLowerCase().includes(q)
    );
  }, [customers, customerSearch]);

  const availableBuyers = useMemo(() => {
    return Array.from(new Set(invoiceGroups.map((g) => g.buyer))).sort();
  }, [invoiceGroups]);

  const buyerFilteredGroups = useMemo(() => {
    if (selectedBuyers.length === 0) return [];
    return invoiceGroups.filter((g) => {
      if (!selectedBuyers.includes(g.buyer)) return false;
      if (!showShipped && shippedInvoiceSet.includes(g.invoice_no.toUpperCase())) return false;
      return true;
    });
  }, [invoiceGroups, selectedBuyers, showShipped, shippedInvoiceSet]);

  const filteredBatchInvoices = useMemo(() => {
    const q = batchSearch.trim().toLowerCase();
    if (!q) return buyerFilteredGroups;
    return buyerFilteredGroups.filter(
      (g) =>
        g.invoice_no.toLowerCase().includes(q) ||
        g.warehouse_code.toLowerCase().includes(q) ||
        g.shipment_method.toLowerCase().includes(q)
    );
  }, [buyerFilteredGroups, batchSearch]);

  const toggleBuyer = (buyer: string) => {
    setSelectedBuyers((prev) =>
      prev.includes(buyer) ? prev.filter((b) => b !== buyer) : [...prev, buyer]
    );
  };

  useEffect(() => {
    setSelStart(null);
    setSelEnd(null);
  }, [customerSearch]);

  useEffect(() => {
    const onUp = () => setIsSelecting(false);
    window.addEventListener('mouseup', onUp);
    return () => window.removeEventListener('mouseup', onUp);
  }, []);

  const getSelectionBounds = useCallback(() => {
    if (!selStart || !selEnd) return null;
    return {
      rMin: Math.min(selStart.r, selEnd.r),
      rMax: Math.max(selStart.r, selEnd.r),
      cMin: Math.min(selStart.c, selEnd.c),
      cMax: Math.max(selStart.c, selEnd.c),
    };
  }, [selStart, selEnd]);

  const isCellSelected = (r: number, c: number) => {
    const b = getSelectionBounds();
    if (!b) return false;
    return r >= b.rMin && r <= b.rMax && c >= b.cMin && c <= b.cMax;
  };

  const escapeExcelCell = (val: string) => {
    if (val.includes('\t') || val.includes('\n') || val.includes('\r') || val.includes('"')) {
      return `"${val.replace(/"/g, '""')}"`;
    }
    return val;
  };

  const copySelectedCellsToClipboard = useCallback(async () => {
    const b = getSelectionBounds();
    if (!b) return;
    const lines: string[] = [];
    for (let r = b.rMin; r <= b.rMax; r++) {
      const rowData = filteredCustomers[r];
      if (!rowData) continue;
      const cells: string[] = [];
      for (let c = b.cMin; c <= b.cMax; c++) {
        const key = CUSTOMER_COLS[c].key;
        const raw = rowData[key] ?? '';
        cells.push(escapeExcelCell(String(raw)));
      }
      lines.push(cells.join('\t'));
    }
    const tsv = lines.join('\r\n');
    try {
      await navigator.clipboard.writeText(tsv);
      const count = (b.rMax - b.rMin + 1) * (b.cMax - b.cMin + 1);
      setCopyToast(`Đã copy ${count} ô (dán thẳng vào Excel được)`);
      setTimeout(() => setCopyToast(''), 2200);
    } catch {
      alert('Không thể copy tự động. Vui lòng thử lại.');
    }
  }, [getSelectionBounds, filteredCustomers]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (activeTab !== 'customers') return;
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c') {
        const b = getSelectionBounds();
        if (!b) return;
        const activeTag = document.activeElement?.tagName.toLowerCase();
        if (activeTag === 'input' || activeTag === 'textarea') return;
        const nativeSel = window.getSelection()?.toString();
        if (nativeSel && nativeSel.length > 0) return;
        e.preventDefault();
        copySelectedCellsToClipboard();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [activeTab, getSelectionBounds, copySelectedCellsToClipboard]);

  const toggleSelect = (id: string) => {
    setSelectedIds((prev) =>
      prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]
    );
  };

  const toggleSelectAll = () => {
    if (selectedIds.length === docs.length) setSelectedIds([]);
    else setSelectedIds(filteredDocs.map((d) => d.id));
  };

  const handleDownloadSelected = async () => {
    const picked = docs.filter((d) => selectedIds.includes(d.id));
    if (picked.length === 0) return;
    for (const doc of picked) {
      await downloadSingleShippingDoc(doc);
    }
  };

  const handleDeleteDoc = (doc: SavedDocRow) => {
    setDeleteTargetDoc(doc);
    setDeleteReason('');
  };

  const confirmDeleteDoc = async () => {
    if (!deleteTargetDoc) return;
    const reason = deleteReason.trim();
    if (!reason) return;
    setDeletingDoc(true);
    try {
      const { error } = await supabase.from('shipping_documents').delete().eq('id', deleteTargetDoc.id);
      if (error) {
        alert('Không thể xóa: ' + error.message);
        return;
      }
      setSelectedIds((prev) => prev.filter((id) => id !== deleteTargetDoc.id));
      if (previewDoc?.id === deleteTargetDoc.id) setPreviewDoc(null);
      setDeleteTargetDoc(null);
      setDeleteReason('');
      loadDocs();
    } finally {
      setDeletingDoc(false);
    }
  };

  const closeCustomerForm = () => {
    setShowAddCustomer(false);
    setEditingCustomerId(null);
    setNewCustomer(emptyCustomer());
  };

  const openEditCustomer = (row: CustomerRow) => {
    setEditingCustomerId(row.id || null);
    setNewCustomer({
      shipment_method: normalizeShipmentMethod(row.shipment_method || 'Ocean & Air'),
      destination_country: row.destination_country || '',
      warehouse_code: row.warehouse_code || '',
      port_of_discharge: row.port_of_discharge || '',
      consignee_name: row.consignee_name || '',
      ship_to: row.ship_to || '',
      notify_party: row.notify_party || '',
      updated_date: row.updated_date || new Date().toISOString().slice(0, 10),
    });
    setShowAddCustomer(true);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleSaveCustomer = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newCustomer.warehouse_code.trim()) return;
    const payload = {
      shipment_method: normalizeShipmentMethod(newCustomer.shipment_method),
      destination_country: newCustomer.destination_country,
      warehouse_code: newCustomer.warehouse_code.trim(),
      port_of_discharge: newCustomer.port_of_discharge,
      consignee_name: newCustomer.consignee_name,
      ship_to: newCustomer.ship_to,
      notify_party: newCustomer.notify_party,
      updated_date: newCustomer.updated_date || new Date().toISOString().slice(0, 10),
    };

    const { error } = editingCustomerId
      ? await supabase
          .from('shipping_customers')
          .update(payload)
          .eq('id', editingCustomerId)
      : await supabase.from('shipping_customers').insert(payload);

    if (!error) {
      closeCustomerForm();
      loadCustomers();
    } else {
      alert('Không thể lưu khách hàng: ' + error.message);
    }
  };

  const handleImportCustomersExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImportingCustomers(true);
    try {
      const buf = await file.arrayBuffer();
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buf);
      const ws = wb.getWorksheet('Cnee info') || wb.worksheets[0];
      if (!ws) throw new Error('Không tìm thấy sheet dữ liệu.');

      const headerMap: Record<string, number> = {};
      ws.getRow(1).eachCell((cell, colNumber) => {
        const key = String(cell.value || '').trim().toLowerCase();
        headerMap[key] = colNumber;
      });

      const getVal = (row: ExcelJS.Row, ...keys: string[]) => {
        for (const k of keys) {
          const col = headerMap[k];
          if (col) {
            const v = row.getCell(col).value;
            if (v === null || v === undefined) return '';
            if (v instanceof Date) return v.toISOString().slice(0, 10);
            if (typeof v === 'object' && 'text' in v) return String((v as any).text).trim();
            return String(v).trim();
          }
        }
        return '';
      };

      const rowsToInsert: CustomerRow[] = [];
      for (let r = 2; r <= ws.rowCount; r++) {
        const row = ws.getRow(r);
        const wh = getVal(row, 'warehouse code');
        if (!wh) continue;
        const rawDate = getVal(row, 'updated date');
        rowsToInsert.push({
          shipment_method: normalizeShipmentMethod(getVal(row, 'shipment method')),
          destination_country: getVal(row, 'destination country'),
          warehouse_code: wh,
          port_of_discharge: getVal(row, 'port of discharge'),
          consignee_name: getVal(row, 'consignee name', 'consignee'),
          ship_to: getVal(row, 'ship to'),
          notify_party: getVal(row, 'notify party'),
          updated_date: rawDate ? rawDate.slice(0, 10) : new Date().toISOString().slice(0, 10),
        });
      }

      if (rowsToInsert.length === 0) throw new Error('File không có dòng dữ liệu hợp lệ.');

      const { error } = await supabase.from('shipping_customers').insert(rowsToInsert);
      if (error) throw error;

      alert(`Đã import thành công ${rowsToInsert.length} dòng Customer data!`);
      loadCustomers();
    } catch (err: any) {
      alert('Lỗi import Excel: ' + (err?.message || String(err)));
    } finally {
      setImportingCustomers(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const findCustomer = (wh: string, method: string): CustomerRow | undefined => {
    const normWh = wh.trim().toUpperCase();
    const normMethod = normalizeShipmentMethod(method).toLowerCase();
    return (
      customers.find(
        (c) =>
          (c.warehouse_code || '').trim().toUpperCase() === normWh &&
          normalizeShipmentMethod(c.shipment_method).toLowerCase() === (normMethod.includes('private parcel') ? 'air' : normMethod)
      ) ||
      customers.find(
        (c) =>
          (c.warehouse_code || '').trim().toUpperCase() === normWh &&
          normalizeShipmentMethod(c.shipment_method).toLowerCase() === 'ocean & air'
      )
    );
  };

  const toggleBatchInv = (invNo: string) => {
    setSelectedBatchInvs((prev) =>
      prev.includes(invNo) ? prev.filter((x) => x !== invNo) : [...prev, invNo]
    );
  };

  const toggleSelectAllBatch = () => {
    const visible = filteredBatchInvoices.map((g) => g.invoice_no);
    const allChecked = visible.length > 0 && visible.every((v) => selectedBatchInvs.includes(v));
    if (allChecked) {
      setSelectedBatchInvs((prev) => prev.filter((v) => !visible.includes(v)));
    } else {
      setSelectedBatchInvs((prev) => Array.from(new Set([...prev, ...visible])));
    }
  };

  const handleGenerateFromLoadPlan = async () => {
    const targetInvNos =
      createMode === 'single'
        ? selectedSingleInv
          ? [selectedSingleInv]
          : []
        : selectedBatchInvs;

    if (targetInvNos.length === 0) {
      alert('Vui lòng chọn ít nhất 1 Invoice.');
      return;
    }

    setSavingDoc(true);
    try {
      const matchedGroups = targetInvNos
        .map((invNo) => invoiceGroups.find((g) => g.invoice_no === invNo))
        .filter((g): g is LoadPlanInvoiceGroup => Boolean(g));

      const payloads = await Promise.all(
        matchedGroups.map(async (group) => {
          const matchedCustomer = findCustomer(group.warehouse_code, group.shipment_method);

          const items: ShippingDocInvoiceItem[] = group.rows.map((r) => ({
            po_number: pickStr(r, 'Customer PO Number', 'po_number', 'po_number', 'customer_po_no', 'Customer PO No.', 'customer_po', 'po_no', 'po'),
            wsv_po_number: pickStr(r, 'factory_po_number', 'wsv_po_number', 'factory_po'),
            buyer_item_number: pickStr(r, 'buyer_item_number', 'buyer_item_number'),
            style_description: pickStr(r, 'style_description', 'style_name', 'style', 'model'),
            color_description: pickStr(r, 'color_description', 'color', 'colour'),
            hts_code: pickStr(r, 'hts_code', 'hts', 'hs_code'),
            quantity: pickNum(r, 'quantity', 'qty', 'quantity_prs', 'order_qty', 'quantity_prs'),
            unit_price: pickNum(r, 'unit_price', 'Unit price (usd)', 'unit_price_usd', 'fob_price', 'price', 'Unit Price (USD)', 'Unit Price'),
            gender: pickStr(r, 'gender'),
          }));

          let totalCartons = 0;
          let totalNW = 0;
          let totalGW = 0;
          let totalVolume = 0;
          const packingBlocks: ShippingDocPackingBlock[] = [];

          for (const item of items) {
            const matchedPls = packingListRows.filter((pl) => {
              const pFty = pickStr(pl, 'factory_po_number').toUpperCase();
              const pPo = pickStr(pl, 'po_number').toUpperCase();
              return (
                (item.wsv_po_number && pFty === item.wsv_po_number.toUpperCase()) ||
                (item.po_number && pPo === item.po_number.toUpperCase())
              );
            });

            for (const pl of matchedPls) {
              const filePath = pickStr(pl, 'file_path');
              const genData = await parseGeneralSheetFromStorage(filePath);

              if (genData && genData.rows.length > 0) {
                totalCartons += genData.totalCtns;
                totalNW += genData.totalNW;
                totalGW += genData.totalGW;
                totalVolume += genData.totalCBM;

                packingBlocks.push({
                  po_number: item.po_number,
                  wsv_po_number: item.wsv_po_number,
                  buyer_item_number: item.buyer_item_number,
                  style_description: item.style_description,
                  color_description: item.color_description || pickStr(pl, 'color'),
                  gender: item.gender || 'Unisex',
                  rows: genData.rows,
                });
                continue;
              }

              totalCartons += pickNum(pl, 'ctns');
              totalNW += pickNum(pl, 'nw');
              totalGW += pickNum(pl, 'gw');
              totalVolume += pickNum(pl, 'cbm');

              const pRows: ShippingDocPackingRow[] = [];
              const sb = pl.size_breakdown;
              if (Array.isArray(sb)) {
                sb.forEach((s: any) => {
                  pRows.push({
                    first_carton: s.first_carton ?? s.from_ctn ?? '',
                    last_carton: s.last_carton ?? s.to_ctn ?? '',
                    size: s.size ?? '',
                    no_of_carton: Number(s.no_of_carton ?? s.ctns ?? 0),
                    quantity_pair: Number(s.quantity_pair ?? s.qty ?? 0),
                    nw_kgs: Number(s.nw_kgs ?? s.nw ?? 0),
                    total_nw_kgs: Number(s.total_nw_kgs ?? s.nw_kgs ?? 0),
                    gw_kgs: Number(s.gw_kgs ?? s.gw ?? 0),
                    total_gw_kgs: Number(s.total_gw_kgs ?? s.gw_kgs ?? 0),
                    volume_cbm: Number(s.volume_cbm ?? s.cbm ?? 0),
                  });
                });
              } else if (sb && typeof sb === 'object') {
                const entries = Object.entries(sb).filter(([, v]) => Number(v) > 0);
                const plQty = pickNum(pl, 'qty') || entries.reduce((acc, [, v]) => acc + Number(v), 0);
                const plCtns = pickNum(pl, 'ctns');
                const plNw = pickNum(pl, 'nw');
                const plGw = pickNum(pl, 'gw');
                const plCbm = pickNum(pl, 'cbm');
                entries.forEach(([size, rawQty], idx) => {
                  const qty = Number(rawQty) || 0;
                  const ratio = plQty > 0 ? qty / plQty : 0;
                  pRows.push({
                    first_carton: idx === 0 ? 1 : '-',
                    last_carton: idx === entries.length - 1 ? plCtns || '-' : '-',
                    size,
                    no_of_carton: idx === 0 ? plCtns : 0,
                    quantity_pair: qty,
                    nw_kgs: plQty > 0 ? Number((plNw / plQty).toFixed(3)) : 0,
                    total_nw_kgs: Number((plNw * ratio).toFixed(2)),
                    gw_kgs: plQty > 0 ? Number((plGw / plQty).toFixed(3)) : 0,
                    total_gw_kgs: Number((plGw * ratio).toFixed(2)),
                    volume_cbm: Number((plCbm * ratio).toFixed(3)),
                  });
                });
              }

              packingBlocks.push({
                po_number: item.po_number,
                  wsv_po_number: item.wsv_po_number,
                buyer_item_number: item.buyer_item_number,
                style_description: item.style_description,
                color_description: item.color_description || pickStr(pl, 'color'),
                gender: item.gender || 'Unisex',
                rows: pRows,
              });
            }
          }

          return {
            invoice_no: group.invoice_no,
            invoice_date: group.invoice_date ? group.invoice_date.slice(0, 10) : null,
            warehouse_code: group.warehouse_code,
            shipment_method: group.shipment_method,
            vessel_flight_no: group.vessel_flight_no || pickStrFlexible(group.rows[0] || {}, 'vessel_flight_no', 'vessel_or_flight_no', 'Vessel or Flight no.', 'vessel_no', 'vessel'),
            vessel_flight_etd: (group.vessel_flight_etd || pickStrFlexible(group.rows[0] || {}, 'vessel_flight_etd', 'vessel_or_flight_etd', 'Vessel or Flight ETD', 'etd') || '').slice(0, 10) || null,
            place_of_delivery: group.place_of_delivery || pickStrFlexible(group.rows[0] || {}, 'place_of_delivery', 'Place of Delivery'),
            consignee_text: matchedCustomer?.consignee_name || '',
            ship_to_text: matchedCustomer?.ship_to || '',
            quantity_prs: group.quantity_prs,
            total_amount: group.total_amount,
            ctns: totalCartons,
            nw_kgs: totalNW,
            gw_kgs: totalGW,
            cbm: totalVolume,
            items_json: items,
            packing_blocks_json: packingBlocks,
          };
        })
      );

      const invNos = payloads.map((p: any) => String(p.invoice_no || '').trim()).filter(Boolean);
      const { data: existingRows, error: dupCheckErr } = await supabase
        .from('shipping_documents')
        .select('invoice_no')
        .in('invoice_no', invNos);
      if (dupCheckErr) throw dupCheckErr;

      if (existingRows && existingRows.length > 0) {
        const dupList = Array.from(new Set(existingRows.map((r: any) => r.invoice_no))).join(', ');
        alert(
          isVi
            ? `Invoice đã tồn tại, không thể tạo trùng: ${dupList}\nVui lòng xóa bản cũ trước khi tạo lại.`
            : `Duplicate invoice(s) already exist: ${dupList}\nPlease delete the existing record before recreating.`
        );
        return;
      }

      const { error } = await supabase.from('shipping_documents').insert(payloads);
      if (error) throw error;

      setShowCreateModal(false);
      await loadDocs();
    } catch (err: any) {
      alert('Lỗi tạo chứng từ: ' + (err?.message || String(err)));
    } finally {
      setSavingDoc(false);
    }
  };

  const bounds = getSelectionBounds();

  const filteredDocs = docs.filter((d) => {
    const q = docSearch.trim().toLowerCase();
    if (!q) return true;
    const items: ShippingDocInvoiceItem[] = Array.isArray(d.items_json) ? d.items_json : [];
    const haystack = [
      d.invoice_no,
      d.warehouse_code,
      d.shipment_method,
      d.place_of_delivery,
      d.vessel_flight_no,
      d.vessel_flight_etd,
      d.quantity_prs,
      d.ctns,
      d.nw_kgs,
      d.gw_kgs,
      d.cbm,
      ...items.flatMap((it) => [
        it.po_number,
        it.wsv_po_number,
        it.buyer_item_number,
        it.style_description,
        it.color_description,
        it.hts_code,
        it.quantity,
      ]),
    ]
      .filter((v) => v !== null && v !== undefined)
      .join(' ')
      .toLowerCase();
    return haystack.includes(q);
  });
  const fmtDDMMMYYYY = (val?: string | null) => {
    if (!val) return '';
    const s = String(val).slice(0, 10);
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return s;
    const months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    return m[3] + '-' + (months[Number(m[2]) - 1] || m[2]) + '-' + m[1];
  };

  const handleExportPdfDoc = async (doc: any, withSignature?: boolean) => {
    const allowed = withSignature
      ? hasPermission('shipping_documents', 'export_pdf_signed')
      : hasPermission('shipping_documents', 'export_pdf');
    if (!allowed) {
      alert(
        withSignature
          ? 'Bạn không có quyền Xuất PDF (kèm chữ ký / mộc).'
          : 'Bạn không có quyền Xuất PDF (không chữ ký).'
      );
      return;
    }
    try {
      const resExcel = await downloadSingleShippingDoc(doc, true);
      if (!resExcel || !resExcel.blob) {
        alert('Không tạo được file Excel tạm để chuyển sang PDF.');
        return;
      }
      const fd = new FormData();
      fd.append('file', resExcel.blob, resExcel.filename);
      fd.append('withSignature', withSignature ? '1' : '0');
      const res = await fetch('/api/export-pdf', { method: 'POST', body: fd });
      if (!res.ok) {
        const err = await res.json().catch(() => ({}));
        throw new Error(err?.error || 'Convert PDF thất bại');
      }
      const pdfBlob = await res.blob();
      const url = URL.createObjectURL(pdfBlob);
      const a = document.createElement('a');
      a.href = url;
      a.download = resExcel.filename.replace(/\.xlsx$/i, '.pdf');
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } catch (err: any) {
      console.error('Export PDF error:', err);
      setPdfNotice({ title: 'Thông báo xuất PDF', message: err?.message || 'Máy chủ tạo PDF đang bận hoặc khởi động lại. Anh/chị vui lòng bấm xuất lại sau vài giây.', countdownSeconds: 10 });
    }
  };

  return (
    <div className="p-6 space-y-5">
      {/* Header */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-2xl font-bold text-slate-900">{isVi ? 'Chứng từ xuất hàng' : 'Shipping Documents'}</h1>
          <p className="text-sm text-slate-500">{isVi ? 'Hóa đơn & phiếu đóng gói nhà máy' : 'Invoices & factory PLs'}</p>
        </div>
        {activeTab === 'docs' ? (
          <div className="flex items-center gap-2">
            <button
              onClick={handleDownloadSelected}
              disabled={selectedIds.length === 0}
              className="px-4 py-2 text-sm font-medium rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 disabled:opacity-40"
            >
              Export Excel ({selectedIds.length})
            </button>
            <button
              type="button"
              onClick={() => {
                setPdfIncludeSignature(false);
                setShowPdfModal(true);
              }}
              disabled={selectedIds.length === 0}
              className="px-3 py-2 text-xs font-medium rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 disabled:opacity-50"
            >
              Export PDF ({selectedIds.length})
            </button>
            <button
              onClick={openCreateModal}
              className="px-4 py-2 text-sm font-medium rounded-lg bg-blue-600 text-white hover:bg-blue-700"
            >
              {isVi ? '+ Tạo Invoice - Packing List' : '+ Create Invoice - Packing List'}
            </button>
          </div>
        ) : (
          <div className="flex items-center gap-2">
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls"
              onChange={handleImportCustomersExcel}
              className="hidden"
            />
            <button
              onClick={() => fileInputRef.current?.click()}
              disabled={importingCustomers}
              className="px-4 py-2 text-sm font-medium rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 disabled:opacity-50"
            >
              {importingCustomers ? 'Importing...' : 'Import Excel'}
            </button>
            <button
              onClick={() => {
                if (showAddCustomer) closeCustomerForm();
                else {
                  setEditingCustomerId(null);
                  setNewCustomer(emptyCustomer());
                  setShowAddCustomer(true);
                }
              }}
              className="px-4 py-2 text-sm font-medium rounded-lg bg-blue-600 text-white hover:bg-blue-700"
            >
              {showAddCustomer ? 'Close Form' : '+ Add Customer'}
            </button>
          </div>
        )}
      </div>

      {/* 2 Tabs */}
      <div className="flex border-b border-slate-200 gap-6">
        <button
          onClick={() => setActiveTab('docs')}
          className={`pb-2.5 text-sm font-medium border-b-2 transition-colors ${
            activeTab === 'docs'
              ? 'border-blue-600 text-blue-600'
              : 'border-transparent text-slate-500 hover:text-slate-700'
          }`}
        >
          {isVi ? 'Chứng từ' : 'Shipping docs'} ({docs.length})
        </button>
        <button
          onClick={() => setActiveTab('customers')}
          className={`pb-2.5 text-sm font-medium border-b-2 transition-colors ${
            activeTab === 'customers'
              ? 'border-blue-600 text-blue-600'
              : 'border-transparent text-slate-500 hover:text-slate-700'
          }`}
        >
          {isVi ? 'Dữ liệu khách hàng' : 'Customer data'} ({customers.length})
        </button>
      </div>

      {/* Tab 1: Shipping docs */}
      {activeTab === 'docs' && (
        <>
        <div className="mb-3 flex items-center gap-2">
          <div className="relative flex-1 max-w-md">
            <input
              type="text"
              value={docSearch}
              onChange={(e) => setDocSearch(e.target.value)}
              placeholder={isVi ? 'Tìm Invoice, PO, FPO, Style, Màu, Kho, Cảng...' : 'Search Invoice, PO, FPO, Style, Color, Warehouse, Port...'}
              className="w-full px-3 py-2 pr-8 text-xs border border-slate-300 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-blue-500"
            />
            {docSearch && (
              <button
                type="button"
                onClick={() => setDocSearch('')}
                className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 text-xs font-bold"
              >
                ×
              </button>
            )}
          </div>
          <span className="text-xs text-slate-500">
            {filteredDocs.length}/{docs.length}
          </span>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl overflow-auto max-h-[calc(100vh-250px)] shadow-sm">
                    <table className="w-auto min-w-full text-xs text-left">
            <thead className="bg-slate-50 text-slate-600 border-b border-slate-200 sticky top-0 z-10 shadow-sm">
              <tr>
                <th className="px-2 py-2.5 w-8 text-center align-middle">
                  <input
                    type="checkbox"
                    checked={docs.length > 0 && selectedIds.length === docs.length}
                    onChange={toggleSelectAll}
                  />
                </th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">Invoice No.</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">PO Number</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">Factory PO Number</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">Buyer Item Number</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">Color Description</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">Destination Country</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">Warehouse Code</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">Style Description</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">Shipment method</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">Quantity (prs)</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">CTNS</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">N.W (kgs)</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">G.W (kgs)</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">CBM</th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words leading-tight">{isVi ? 'Thao tác' : 'Actions'}</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {loadingDocs ? (
                <tr>
                  <td colSpan={16} className="p-6 text-center text-slate-400">
                    Đang tải danh sách...
                  </td>
                </tr>
              ) : docs.length === 0 ? (
                <tr>
                  <td colSpan={16} className="p-8 text-center text-slate-400">
                    {isVi ? 'Chưa có bộ chứng từ nào. Bấm' : 'No shipping documents yet. Click'} <b>{isVi ? '+ Tạo Invoice - Packing List' : '+ Create Invoice - Packing List'}</b> {isVi ? 'để tạo mới.' : 'to create one.'}
                  </td>
                </tr>
              ) : (
                filteredDocs.map((d) => {
                  const items = Array.isArray(d.items_json) ? d.items_json : [];
                  const uniqJoin = (vals: string[]) => {
                    const u = Array.from(new Set(vals.map((v) => (v || '').trim()).filter(Boolean)));
                    return u.length > 0 ? u.join('\n') : '-';
                  };
                  const uniqArr = (vals: string[]) =>
                    Array.from(new Set(vals.map((v) => (v || '').trim()).filter(Boolean)));
                  const poArr = uniqArr(items.map((it) => it.po_number));
                  const ftyPoArr = uniqArr(items.map((it) => it.wsv_po_number));
                  const poList = poArr.join('\n') || '-';
                  const ftyPoList = ftyPoArr.join('\n') || '-';
                  const buyerItemList = uniqJoin(items.map((it) => it.buyer_item_number));
                  const colorList = uniqJoin(items.map((it) => it.color_description));
                  const styleList = uniqJoin(items.map((it) => it.style_description));
                  const matchedCust = findCustomer(d.warehouse_code || '', d.shipment_method || '');
                  const destCountry = d.place_of_delivery || matchedCust?.destination_country || '-';

                  return (
                    <tr key={d.id} className="hover:bg-slate-50 align-top">
                      <td className="px-2 py-2.5 whitespace-nowrap align-middle">
                        <input
                          type="checkbox"
                          checked={selectedIds.includes(d.id)}
                          onChange={() => toggleSelect(d.id)}
                        />
                      </td>
                      <td className="px-2 py-2.5 whitespace-nowrap align-middle">
                        <button
                          type="button"
                          onClick={() => {
                            setPreviewDoc(d);
                            setPreviewTab('invoice');
                          }}
                          className="font-medium text-blue-600 hover:underline"
                        >
                          {d.invoice_no}
                        </button>
                      </td>
                      <td className="px-2 py-2.5 text-xs whitespace-nowrap align-middle" title={poArr.length > 1 ? poList : undefined}>
                        <div className="inline-flex items-center gap-1">
                          <span>{poArr[0] || '-'}</span>
                          {poArr.length > 1 && (
                            <span className="px-1.5 py-0.5 text-[10px] font-medium bg-slate-100 text-slate-600 rounded border border-slate-200 cursor-help">
                              +{poArr.length - 1}
                            </span>
                          )}
                        </div>
                      </td>
                      <td className="px-2 py-2.5 text-xs whitespace-nowrap align-middle" title={ftyPoArr.length > 1 ? ftyPoList : undefined}>
                        <div className="inline-flex items-center gap-1">
                          <span>{ftyPoArr[0] || '-'}</span>
                          {ftyPoArr.length > 1 && (
                            <span className="px-1.5 py-0.5 text-[10px] font-medium bg-slate-100 text-slate-600 rounded border border-slate-200 cursor-help">
                              +{ftyPoArr.length - 1}
                            </span>
                          )}
                        </div>
                      </td>
                      <td className="px-2 py-2.5 text-xs whitespace-nowrap align-middle">{buyerItemList}</td>
                      <td className="px-2 py-2.5 text-xs whitespace-nowrap align-middle">{colorList}</td>
                      <td className="px-2 py-2.5 whitespace-nowrap text-xs align-middle">{destCountry}</td>
                      <td className="px-2 py-2.5 whitespace-nowrap text-xs align-middle">{d.warehouse_code || '-'}</td>
                      <td className="px-2 py-2.5 text-xs whitespace-nowrap align-middle">{styleList}</td>
                      <td className="px-2 py-2.5 whitespace-nowrap text-xs align-middle">{d.shipment_method || '-'}</td>
                      <td className="px-2 py-2.5 text-right whitespace-nowrap align-middle">{Number(d.quantity_prs || 0).toLocaleString()}</td>
                      <td className="px-2 py-2.5 text-right whitespace-nowrap align-middle">{Number(d.ctns || 0)}</td>
                      <td className="px-2 py-2.5 text-right whitespace-nowrap align-middle">{Number(d.nw_kgs || 0).toFixed(2)}</td>
                      <td className="px-2 py-2.5 text-right whitespace-nowrap align-middle">{Number(d.gw_kgs || 0).toFixed(2)}</td>
                      <td className="px-2 py-2.5 text-right whitespace-nowrap align-middle">{Number(d.cbm || 0).toFixed(2)}</td>
                      <td className="px-2 py-2.5 text-center whitespace-nowrap align-middle">
                        <div className="inline-flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => {
                              setPreviewDoc(d);
                              setPreviewTab('invoice');
                            }}
                            className="px-2 py-1 text-xs font-medium rounded border border-slate-300 bg-white text-slate-700 hover:bg-blue-50 hover:text-blue-700 hover:border-blue-300"
                          >
                            Xem
                          </button>
                          <button
                            type="button"
                            onClick={() => downloadSingleShippingDoc(d)}
                            className="px-2 py-1 text-xs font-medium rounded border border-slate-300 bg-white text-slate-700 hover:bg-emerald-50 hover:text-emerald-700 hover:border-emerald-300"
                          >
                            Tải
                          </button>
                          <button
                            type="button"
                            onClick={() => handleDeleteDoc(d)}
                            className="px-2 py-1 text-xs font-medium rounded border border-slate-300 bg-white text-red-600 hover:bg-red-50 hover:border-red-300"
                          >
                            Xóa
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
        </>
      )}

      {/* Tab 2: Customer data */}
      {activeTab === 'customers' && (
        <div className="space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <input
              type="text"
              placeholder="Tìm theo Warehouse code, Country, Shipment method, Consignee..."
              value={customerSearch}
              onChange={(e) => setCustomerSearch(e.target.value)}
              className="w-full max-w-md px-3 py-2 text-sm border border-slate-300 rounded-lg"
            />
            <div className="flex items-center gap-3 text-xs text-slate-500">
              {copyToast ? (
                <span className="text-emerald-600 font-medium">{copyToast}</span>
              ) : bounds ? (
                <span>
                  Đang chọn {(bounds.rMax - bounds.rMin + 1) * (bounds.cMax - bounds.cMin + 1)} ô — bấm <b>Ctrl+C</b> để copy
                </span>
              ) : (
                <span>Kéo chuột hoặc Shift+Click để chọn vùng ô như Excel</span>
              )}
              {bounds && (
                <button
                  type="button"
                  onClick={copySelectedCellsToClipboard}
                  className="px-3 py-1.5 text-xs font-medium rounded-lg border border-blue-200 bg-blue-50 text-blue-700 hover:bg-blue-100"
                >
                  Copy Selected
                </button>
              )}
            </div>
          </div>

          {showAddCustomer && (
            <form
              onSubmit={handleSaveCustomer}
              className="bg-slate-50 border border-slate-200 rounded-xl p-4 space-y-4"
            >
              <div className="flex items-center justify-between">
                <h3 className="text-sm font-semibold text-slate-800">
                  {editingCustomerId
                    ? `Sửa thông tin Customer (${newCustomer.warehouse_code})`
                    : 'Thêm Customer mới'}
                </h3>
                <button
                  type="button"
                  onClick={closeCustomerForm}
                  className="text-slate-400 hover:text-slate-700 text-xl leading-none px-1"
                  title="Đóng"
                >
                  &times;
                </button>
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
                <div>
                  <label className="block text-xs font-medium text-slate-600 mb-1">Shipment method</label>
                  <select
                    value={newCustomer.shipment_method}
                    onChange={(e) => setNewCustomer({ ...newCustomer, shipment_method: e.target.value })}
                    className="w-full px-3 py-2 text-sm border rounded-lg bg-white"
                  >
                    <option value="Ocean & Air">Ocean &amp; Air</option>
                    <option value="Ocean">Ocean</option>
                    <option value="Air">Air</option>
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600 mb-1">Destination Country</label>
                  <input
                    placeholder="VD: BELGIUM"
                    value={newCustomer.destination_country}
                    onChange={(e) => setNewCustomer({ ...newCustomer, destination_country: e.target.value })}
                    className="w-full px-3 py-2 text-sm border rounded-lg bg-white"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600 mb-1">Warehouse code *</label>
                  <input
                    required
                    placeholder="VD: IC CN SHA"
                    value={newCustomer.warehouse_code}
                    onChange={(e) => setNewCustomer({ ...newCustomer, warehouse_code: e.target.value })}
                    className="w-full px-3 py-2 text-sm border rounded-lg bg-white"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600 mb-1">Port of discharge</label>
                  <input
                    placeholder="VD: Antwerp BE"
                    value={newCustomer.port_of_discharge}
                    onChange={(e) => setNewCustomer({ ...newCustomer, port_of_discharge: e.target.value })}
                    className="w-full px-3 py-2 text-sm border rounded-lg bg-white"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600 mb-1">Updated date</label>
                  <input
                    type="date"
                    value={newCustomer.updated_date || ''}
                    onChange={(e) => setNewCustomer({ ...newCustomer, updated_date: e.target.value })}
                    className="w-full px-3 py-2 text-sm border rounded-lg bg-white"
                  />
                </div>
              </div>
              <div className="grid grid-cols-1 lg:grid-cols-3 gap-3">
                <div>
                  <label className="block text-xs font-medium text-slate-600 mb-1">Consignee name *</label>
                  <textarea
                    required
                    rows={10}
                    placeholder="Consignee name & address"
                    value={newCustomer.consignee_name}
                    onChange={(e) => setNewCustomer({ ...newCustomer, consignee_name: e.target.value })}
                    className="w-full px-3 py-2 text-xs leading-relaxed border rounded-lg bg-white resize-y"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600 mb-1">Ship to *</label>
                  <textarea
                    required
                    rows={10}
                    placeholder="Ship to address & contact"
                    value={newCustomer.ship_to}
                    onChange={(e) => setNewCustomer({ ...newCustomer, ship_to: e.target.value })}
                    className="w-full px-3 py-2 text-xs leading-relaxed border rounded-lg bg-white resize-y"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600 mb-1">Notify Party</label>
                  <textarea
                    rows={10}
                    placeholder="Notify Party address & contact"
                    value={newCustomer.notify_party}
                    onChange={(e) => setNewCustomer({ ...newCustomer, notify_party: e.target.value })}
                    className="w-full px-3 py-2 text-xs leading-relaxed border rounded-lg bg-white resize-y"
                  />
                </div>
              </div>
              <div className="flex items-center justify-end gap-2 pt-1">
                <button
                  type="button"
                  onClick={closeCustomerForm}
                  className="px-4 py-2 text-sm font-medium rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-100"
                >
                  Quay lại / Đóng
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 text-sm font-medium rounded-lg bg-blue-600 text-white hover:bg-blue-700"
                >
                  {editingCustomerId ? 'Update Customer' : 'Save Customer'}
                </button>
              </div>
            </form>
          )}

          <div className="bg-white border border-slate-200 rounded-xl overflow-x-auto shadow-sm">
            <table className="w-full text-sm text-left border-collapse select-none">
              <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                <tr>
                  {CUSTOMER_COLS.map((col, cIdx) => (
                    <th
                      key={col.key}
                      className={`p-3 border-r border-slate-200 whitespace-nowrap ${
                        cIdx >= 4 && cIdx <= 6 ? 'min-w-[220px]' : ''
                      }`}
                    >
                      {col.label}
                    </th>
                  ))}
                  <th className="p-3 whitespace-nowrap text-center">{isVi ? 'Thao tác' : 'Actions'}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredCustomers.length === 0 ? (
                  <tr>
                    <td colSpan={9} className="p-6 text-center text-slate-400">
                      Chưa có dữ liệu khách hàng. Bấm <b>Import Excel</b> để nạp file <b>Consignee Info.xlsx</b>.
                    </td>
                  </tr>
                ) : (
                  filteredCustomers.map((row, rIdx) => (
                    <tr key={row.id || rIdx} className="align-top">
                      {CUSTOMER_COLS.map((col, cIdx) => {
                        const selected = isCellSelected(rIdx, cIdx);
                        const val = row[col.key] || '-';
                        return (
                          <td
                            key={col.key}
                            onMouseDown={(e) => {
                              if (e.button !== 0) return;
                              if (e.shiftKey && selStart) {
                                setSelEnd({ r: rIdx, c: cIdx });
                              } else {
                                setSelStart({ r: rIdx, c: cIdx });
                                setSelEnd({ r: rIdx, c: cIdx });
                                setIsSelecting(true);
                              }
                            }}
                            onMouseEnter={() => {
                              if (isSelecting) {
                                setSelEnd({ r: rIdx, c: cIdx });
                              }
                            }}
                            className={`p-3 border-r border-slate-100 cursor-cell transition-colors ${
                              cIdx >= 4 && cIdx <= 6
                                ? 'whitespace-pre-line text-xs'
                                : 'whitespace-nowrap'
                            } ${cIdx === 2 ? 'font-medium' : ''} ${
                              selected
                                ? 'bg-blue-100/80 outline outline-1 outline-blue-500 -outline-offset-1'
                                : 'hover:bg-slate-50'
                            }`}
                          >
                            {val}
                          </td>
                        );
                      })}
                      <td className="p-3 text-center whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => openEditCustomer(row)}
                          className="px-2.5 py-1 text-xs font-medium rounded border border-slate-300 bg-white text-slate-700 hover:bg-blue-50 hover:text-blue-700 hover:border-blue-300"
                        >
                          Sửa
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Create Invoice - Packing List Modal (Single / Batch Invoice from Load Plan) */}
      {showCreateModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4">
          <div className="bg-white rounded-xl shadow-xl w-full max-w-2xl p-6 space-y-4">
            <div className="flex items-center justify-between">
              <div>
                <h2 className="text-lg font-bold text-slate-900">Create Invoice - Packing List</h2>
                <p className="text-xs text-slate-500">
                  {isVi ? 'Tự động đọc dữ liệu từ Load Plan & Packing List' : 'Auto-read data from Load Plan & Packing List'}
                </p>
              </div>
              <button
                onClick={() => setShowCreateModal(false)}
                className="text-slate-400 hover:text-slate-600 text-xl leading-none"
              >
                &times;
              </button>
            </div>

            {/* Buyer Filter (mac dinh chi chon ON, ASP bo chon) */}
            {availableBuyers.length > 0 && (
              <div className="flex flex-wrap items-center gap-2 text-xs">
                <span className="font-medium text-slate-600">{isVi ? 'Khách hàng:' : 'Buyer:'}</span>
                {availableBuyers.map((b) => {
                  const active = selectedBuyers.includes(b);
                  return (
                    <label
                      key={b}
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full border cursor-pointer transition-colors ${
                        active
                          ? 'bg-blue-50 border-blue-400 text-blue-700 font-medium'
                          : 'bg-white border-slate-300 text-slate-500 hover:bg-slate-50'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={active}
                        onChange={() => toggleBuyer(b)}
                        className="accent-blue-600"
                      />
                      {b}
                    </label>
                  );
                })}
                <label
                  className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full border cursor-pointer transition-colors ${
                    showShipped
                      ? 'border-amber-500 bg-amber-50 text-amber-700 font-medium'
                      : 'border-slate-300 bg-white text-slate-600'
                  }`}
                >
                  <input
                    type="checkbox"
                    checked={showShipped}
                    onChange={(e) => setShowShipped(e.target.checked)}
                  />
                  Shipped
                </label>
              </div>
            )}

            {/* Mode Toggle */}
            <div className="grid grid-cols-2 gap-2 p-1 bg-slate-100 rounded-lg">
              <button
                type="button"
                onClick={() => setCreateMode('single')}
                className={`py-2 text-sm font-medium rounded-md transition-colors ${
                  createMode === 'single'
                    ? 'bg-white text-blue-600 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Single Invoice
              </button>
              <button
                type="button"
                onClick={() => setCreateMode('batch')}
                className={`py-2 text-sm font-medium rounded-md transition-colors ${
                  createMode === 'batch'
                    ? 'bg-white text-blue-600 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Batch Invoice ({selectedBatchInvs.length})
              </button>
            </div>

            {loadingLoadPlan ? (
              <div className="h-[340px] flex items-center justify-center text-center text-sm text-slate-400">
                Đang đọc danh sách Invoice từ Load Plan...
              </div>
            ) : invoiceGroups.length === 0 ? (
              <div className="h-[340px] flex items-center justify-center text-center text-sm text-slate-400">
                Không tìm thấy Invoice nào trong bảng <b>shipping_summary</b>.
              </div>
            ) : createMode === 'single' ? (
              <div className="space-y-3">
                <div className="h-[250px] overflow-y-auto">
                  <label className="block text-xs font-medium text-slate-600 mb-1">
                    {isVi ? 'Chọn số Invoice' : 'Select Invoice No.'} ({buyerFilteredGroups.length} {isVi ? 'invoice khả dụng' : 'available'})
                  </label>
                  <select
                    value={selectedSingleInv}
                    onChange={(e) => setSelectedSingleInv(e.target.value)}
                    className="w-full px-3 py-2.5 text-sm border border-slate-300 rounded-lg bg-white"
                  >
                    {buyerFilteredGroups.map((g) => (
                      <option key={g.invoice_no} value={g.invoice_no}>
                        {g.invoice_no} — {g.warehouse_code || 'No WH'} ({g.po_count} PO, {g.quantity_prs.toLocaleString()} prs)
                      </option>
                    ))}
                  </select>
                </div>

                {(() => {
                  const picked = invoiceGroups.find((g) => g.invoice_no === selectedSingleInv);
                  if (!picked) return null;
                  return (
                    <div className="bg-slate-50 border border-slate-200 rounded-lg p-3 grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs">
                      <div>
                        <span className="text-slate-400 block">Warehouse</span>
                        <span className="font-semibold text-slate-800">{picked.warehouse_code || '-'}</span>
                      </div>
                      <div>
                        <span className="text-slate-400 block">Method</span>
                        <span className="font-semibold text-slate-800">{picked.shipment_method || '-'}</span>
                      </div>
                      <div>
                        <span className="text-slate-400 block">Total Qty</span>
                        <span className="font-semibold text-slate-800">{picked.quantity_prs.toLocaleString()} prs</span>
                      </div>
                      <div>
                        <span className="text-slate-400 block">Total Amount</span>
                        <span className="font-semibold text-slate-800">
                          ${picked.total_amount.toLocaleString(undefined, { minimumFractionDigits: 2 })}
                        </span>
                      </div>
                    </div>
                  );
                })()}
              </div>
            ) : (
              <div className="space-y-2">
                <input
                  type="text"
                  placeholder={isVi ? "Tìm số Invoice, mã kho..." : "Search Invoice No., Warehouse code..."}
                  value={batchSearch}
                  onChange={(e) => setBatchSearch(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                />
                <div className="border border-slate-200 rounded-lg overflow-hidden h-[288px] overflow-y-auto">
                  <table className="w-full text-xs text-left">
                    <thead className="bg-slate-50 text-slate-600 sticky top-0 border-b border-slate-200">
                      <tr>
                        <th className="p-2.5 w-8">
                          <input
                            type="checkbox"
                            checked={
                              filteredBatchInvoices.length > 0 &&
                              filteredBatchInvoices.every((g) => selectedBatchInvs.includes(g.invoice_no))
                            }
                            onChange={toggleSelectAllBatch}
                          />
                        </th>
                        <th className="p-2.5">Invoice No.</th>
                        <th className="p-2.5">Warehouse</th>
                        <th className="p-2.5">Method</th>
                        <th className="p-2.5 text-right">POs</th>
                        <th className="p-2.5 text-right">Qty (prs)</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {filteredBatchInvoices.map((g) => {
                        const checked = selectedBatchInvs.includes(g.invoice_no);
                        return (
                          <tr
                            key={g.invoice_no}
                            onClick={() => toggleBatchInv(g.invoice_no)}
                            className={`cursor-pointer ${checked ? 'bg-blue-50' : 'hover:bg-slate-50'}`}
                          >
                            <td className="p-2.5" onClick={(e) => e.stopPropagation()}>
                              <input
                                type="checkbox"
                                checked={checked}
                                onChange={() => toggleBatchInv(g.invoice_no)}
                              />
                            </td>
                            <td className="p-2.5 font-medium text-blue-600">{g.invoice_no}</td>
                            <td className="p-2.5">{g.warehouse_code || '-'}</td>
                            <td className="p-2.5">{g.shipment_method || '-'}</td>
                            <td className="p-2.5 text-right">{g.po_count}</td>
                            <td className="p-2.5 text-right">{g.quantity_prs.toLocaleString()}</td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button
                type="button"
                onClick={() => setShowCreateModal(false)}
                className="px-4 py-2 text-sm rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-50"
              >
                Close
              </button>
              <button
                type="button"
                onClick={handleGenerateFromLoadPlan}
                disabled={
                  savingDoc ||
                  loadingLoadPlan ||
                  (createMode === 'single' ? !selectedSingleInv : selectedBatchInvs.length === 0)
                }
                className="px-4 py-2 text-sm font-medium rounded-lg bg-blue-600 text-white hover:bg-blue-700 disabled:opacity-50"
              >
                {savingDoc
                  ? 'Đang tạo chứng từ...'
                  : createMode === 'batch'
                    ? ` (${selectedBatchInvs.length})`
                    : (isVi ? 'Tạo chứng từ' : 'Create Documents')}
              </button>
            </div>
          </div>
        </div>
      )}
      {/* Preview Invoice - Packing List Modal (Bam sat ban chuan ON-WSV260039_Inv-pkl.xlsx) */}
      {previewDoc && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4">
          <div className="bg-slate-100 rounded-xl shadow-2xl w-full max-w-6xl max-h-[92vh] flex flex-col overflow-hidden">
            {/* Toolbar */}
            <div className="px-5 py-3 bg-white border-b border-slate-200 flex items-center justify-between gap-3">
              <div className="flex items-center gap-4">
                <div>
                  <h2 className="text-base font-bold text-slate-900">
                    Xem trước chứng từ: {previewDoc.invoice_no}
                  </h2>
                  <p className="text-xs text-slate-500">
                    Bố cục chuẩn theo mẫu ON-WSV260039_Inv-pkl.xlsx
                  </p>
                </div>
                <div className="flex bg-slate-100 p-1 rounded-lg text-xs font-medium">
                  <button
                    type="button"
                    onClick={() => setPreviewTab('invoice')}
                    className={`px-3 py-1.5 rounded-md transition-colors ${
                      previewTab === 'invoice'
                        ? 'bg-white text-blue-600 shadow-sm'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Invoice ({(previewDoc.items_json || []).length})
                  </button>
                  <button
                    type="button"
                    onClick={() => setPreviewTab('packing')}
                    className={`px-3 py-1.5 rounded-md transition-colors ${
                      previewTab === 'packing'
                        ? 'bg-white text-blue-600 shadow-sm'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Packing list ({(previewDoc.packing_blocks_json || []).length})
                  </button>
                </div>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => downloadSingleShippingDoc(previewDoc)}
                  className="px-3.5 py-1.5 text-xs font-medium rounded-lg bg-emerald-600 text-white hover:bg-emerald-700"
                >
                  Download Excel (.xlsx)
                </button>
                <button
                  type="button"
                  onClick={() => setPreviewDoc(null)}
                  className="text-slate-400 hover:text-slate-700 text-2xl leading-none px-1"
                >
                  &times;
                </button>
              </div>
            </div>

            {/* A4 Sheet Area */}
            <div className="flex-1 overflow-y-auto p-6">
              <div id="pdf-export-area" className="bg-white border border-slate-300 shadow-sm mx-auto max-w-[1000px] p-8 text-slate-900 text-[11px] leading-snug font-sans">
                {previewTab === 'invoice' ? (
                  <div className="space-y-3">
                    <div className="text-center text-lg font-bold tracking-wider pb-2">
                      COMMERCIAL INVOICE
                    </div>

                    {/* Grid 1-8 */}
                    <div className="grid grid-cols-2 border border-slate-900">
                      {/* 1. Manufacturer / Seller */}
                      <div className="border-r border-b border-slate-900 p-2.5">
                        <div className="font-bold">1. Manufacturer/ Seller:</div>
                        <div className="mt-1">
                          WHISTLING SCIF (VIET NAM) CO., LTD<br />
                          Lot B-5B5-CN, My Phuoc 3 Industrial Park, Thoi Hoa Ward,<br />
                          Ho Chi Minh City, Vietnam<br />
                          Tax ID#: 3703454267
                        </div>
                      </div>

                      {/* 5. Invoice Number & Date */}
                      <div className="border-b border-slate-900 p-2.5">
                        <div className="font-bold mb-1">5. Invoice Number &amp; Date</div>
                        <div className="grid grid-cols-[110px_1fr] gap-y-0.5">
                          <span>Invoice No.:</span>
                          <span className="font-bold">{previewDoc.invoice_no}</span>
                          <span>Invoice date:</span>
                          <span>{previewDoc.invoice_date ? fmtDDMMMYYYY(previewDoc.invoice_date) : ''}</span>
                        </div>
                      </div>

                      {/* 2. Consignee + Warehouse Code */}
                      <div className="border-r border-b border-slate-900 p-2.5">
                        <div className="flex justify-between items-center mb-1">
                          <span className="font-bold">2.Consignee:</span>
                          <span className="text-[10px]">
                            <b>Warehouse Code</b>: {previewDoc.warehouse_code || '-'}
                          </span>
                        </div>
                        <div className="whitespace-pre-line">
                          {previewDoc.consignee_text || (
                            <span className="text-red-600 italic">(Chưa khớp Customer data)</span>
                          )}
                        </div>
                      </div>

                      {/* 6. Payment information (FIXED) */}
                      <div className="border-b border-slate-900 p-2.5">
                        <div className="font-bold mb-1">6. Payment information</div>
                        <div>Payment terms: T/T 60 days after shipment</div>
                        <div className="grid grid-cols-[90px_1fr] gap-y-0.5 mt-0.5">
                          <span>Beneficiary:</span><span>CT TNHH WHISTLING SCIF VN</span>
                          <span>Bank Name:</span><span>An Binh Commercial Joint Stock Bank<br />Ho Chi Minh City Brand</span>
                          <span>Address:</span><span>Lot B-5B5-CN, My Phuoc 3 Industrial Park,<br />Thoi Hoa Ward, Ho Chi Minh City, Vietnam</span>
                          <span>Account No:</span><span>0521000636304</span>
                          <span>Swift Code:</span><span>ABBKVNVX</span>
                        </div>
                      </div>

                      {/* 3. Ship to */}
                      <div className="border-r border-b border-slate-900 p-2.5">
                        <div className="font-bold mb-1">3.Ship to</div>
                        <div className="whitespace-pre-line">
                          {previewDoc.ship_to_text || (
                            <span className="text-red-600 italic">(Chưa khớp Customer data)</span>
                          )}
                        </div>
                      </div>

                      {/* 7. Vessel / Flight information */}
                      <div className="border-b border-slate-900 p-2.5">
                        <div className="font-bold mb-1">7. Vessel / Flight information</div>
                        <div className="grid grid-cols-[120px_1fr] gap-y-0.5">
                          <span>Shipment method:</span><span>{previewDoc.shipment_method || '-'}</span>
                          <span>Vessel / Flight no.</span><span>{previewDoc.vessel_flight_no || '-'}</span>
                          <span>Vessel / Flight ETD</span><span>{previewDoc.vessel_flight_etd || '-'}</span>
                          <span>Ship From:</span><span>HO CHI MINH CITY - VIET NAM</span>
                          <span>Place of Delivery</span><span>{previewDoc.place_of_delivery || '-'}</span>
                          <span>Incoterm:</span><span>FOB</span>
                        </div>
                      </div>

                      {/* 4. Invoice to (FIXED) */}
                      <div className="border-r border-slate-900 p-2.5">
                        <div className="font-bold mb-1">4.Invoice to</div>
                        <div>
                          On AG<br />
                          Förrlibuckstrasse 190<br />
                          Zurich 8005<br />
                          CH
                        </div>
                      </div>

                      {/* 8. Country of origin (FIXED) */}
                      <div className="p-2.5">
                        <div className="font-bold mb-1">8.Country of origin</div>
                        <div className="font-bold">VIETNAM</div>
                      </div>
                    </div>

                    {/* 9. Shipment information */}
                    <div className="font-bold pt-1">9.Shipment information</div>
                    <table className="w-full border border-slate-900 border-collapse text-[10.5px]">
                      <thead>
                        <tr className="bg-slate-50">
                          <th className="border border-slate-900 p-1.5 text-center">PO Number</th>
                          <th className="border border-slate-900 p-1.5 text-center">WSV PO Number</th>
                          <th className="border border-slate-900 p-1.5 text-center">Buyer Item Number</th>
                          <th className="border border-slate-900 p-1.5 text-center">Style Description</th>
                          <th className="border border-slate-900 p-1.5 text-center">Color Description</th>
                          <th className="border border-slate-900 p-1.5 text-center">HTS Code</th>
                          <th className="border border-slate-900 p-1.5 text-center">Quantity (prs)</th>
                          <th className="border border-slate-900 p-1.5 text-center">Unit price (usd)</th>
                          <th className="border border-slate-900 p-1.5 text-center">Amount (usd)</th>
                        </tr>
                      </thead>
                      <tbody>
                        {(previewDoc.items_json || []).map((item, idx) => {
                          const qty = Number(item.quantity || 0);
                          const price = Number(item.unit_price || 0);
                          const amt = qty * price;
                          return (
                            <tr key={idx}>
                              <td className="border border-slate-900 p-1.5">{item.po_number || '-'}</td>
                              <td className="border border-slate-900 p-1.5">{item.wsv_po_number || '-'}</td>
                              <td className="border border-slate-900 p-1.5">{item.buyer_item_number || '-'}</td>
                              <td className="border border-slate-900 p-1.5">{item.style_description || '-'}</td>
                              <td className="border border-slate-900 p-1.5">{item.color_description || '-'}</td>
                              <td className="border border-slate-900 p-1.5 text-center">{item.hts_code || '-'}</td>
                              <td className="border border-slate-900 p-1.5 text-right">{qty.toLocaleString()}</td>
                              <td className="border border-slate-900 p-1.5 text-right">{price.toFixed(2)}</td>
                              <td className="border border-slate-900 p-1.5 text-right">
                                {amt.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                              </td>
                            </tr>
                          );
                        })}
                        <tr className="font-bold">
                          <td colSpan={6} className="border border-slate-900 p-1.5">TOTAL</td>
                          <td className="border border-slate-900 p-1.5 text-right">
                            {Number(previewDoc.quantity_prs || 0).toLocaleString()}
                          </td>
                          <td className="border border-slate-900 p-1.5"></td>
                          <td className="border border-slate-900 p-1.5 text-right">
                            {Number(previewDoc.total_amount || 0).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                        </tr>
                        <tr>
                          <td colSpan={8} className="border border-slate-900 p-1.5">Extra cost (if any)</td>
                          <td className="border border-slate-900 p-1.5"></td>
                        </tr>
                        <tr className="font-bold bg-slate-50">
                          <td colSpan={8} className="border border-slate-900 p-1.5">GRAND TOTAL</td>
                          <td className="border border-slate-900 p-1.5 text-right">
                            {Number(previewDoc.total_amount || 0).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                        </tr>
                      </tbody>
                    </table>

                    <div className="pt-1">
                      <span className="font-bold">TOTAL IN WORDS: </span>
                      <span className="font-bold">{numberToWordsUSD(Number(previewDoc.total_amount || 0))}</span>
                    </div>

                    <div className="grid grid-cols-2 pt-3">
                      <div className="grid grid-cols-[120px_70px_50px] gap-y-0.5 text-[11px]">
                        <span>Total quantity</span>
                        <span className="text-right font-semibold">{Number(previewDoc.quantity_prs || 0).toLocaleString()}</span>
                        <span>PAIR</span>
                        <span>No. of cartons</span>
                        <span className="text-right font-semibold">{Number(previewDoc.ctns || 0)}</span>
                        <span>CTNS</span>
                        <span>N.W (kgs):</span>
                        <span className="text-right font-semibold">{Number(previewDoc.nw_kgs || 0).toFixed(2)}</span>
                        <span>KGS</span>
                        <span>G.W (kgs):</span>
                        <span className="text-right font-semibold">{Number(previewDoc.gw_kgs || 0).toFixed(2)}</span>
                        <span>KGS</span>
                      </div>
                      <div className="text-center">
                        <div className="font-bold">WHISTLING SCIF (VIETNAM) CO.,LTD</div>
                      </div>
                    </div>
                  </div>
                ) : (
                  <div className="space-y-3">
                    <div className="text-center text-lg font-bold tracking-wider pb-2">
                      PACKING LIST
                    </div>

                    {/* Header */}
                    <div className="grid grid-cols-2 border border-slate-900">
                      <div className="border-r border-b border-slate-900 p-2.5">
                        <div className="font-bold">1. Manufacturer/ Seller:</div>
                        <div className="mt-1">
                          WHISTLING SCIF (VIET NAM) CO., LTD<br />
                          Lot B-5B5-CN, My Phuoc 3 Industrial Park, Thoi Hoa Ward,<br />
                          Ho Chi Minh City, Vietnam<br />
                          Tax ID#: 3703454267
                        </div>
                      </div>
                      <div className="border-b border-slate-900 p-2.5">
                        <div className="font-bold mb-1">2.Consignee:</div>
                        <div className="whitespace-pre-line">{previewDoc.consignee_text || '-'}</div>
                      </div>
                      <div className="border-r border-b border-slate-900 p-2.5">
                        <div className="font-bold mb-1">3.Ship to</div>
                        <div className="whitespace-pre-line">{previewDoc.ship_to_text || '-'}</div>
                      </div>
                      <div className="border-b border-slate-900 p-2.5">
                        <div className="font-bold mb-1">4. Vessel / Flight information</div>
                        <div className="grid grid-cols-[120px_1fr] gap-y-0.5">
                          <span>Shipment method:</span><span>{previewDoc.shipment_method || '-'}</span>
                          <span>Vessel or Flight no.</span><span>{previewDoc.vessel_flight_no || '-'}</span>
                          <span>Vessel or Flight ETD</span><span>{previewDoc.vessel_flight_etd || '-'}</span>
                          <span>Ship From:</span><span>HO CHI MINH CITY - VIET NAM</span>
                          <span>Place of Delivery:</span><span>{previewDoc.place_of_delivery || '-'}</span>
                          <span>Incoterm:</span><span>FOB</span>
                        </div>
                      </div>
                      <div className="col-span-2 p-2.5 border-b border-slate-900">
                        <span className="font-bold">5.Country of origin: </span>
                        <span className="font-bold">VIETNAM</span>
                      </div>
                      <div className="col-span-2 p-1.5 text-center font-bold bg-slate-50">
                        Particulars
                      </div>
                    </div>

                    {/* I. SUMMARY INFORMATION */}
                    <div>
                      <div className="font-bold mb-1">I. SUMMARY INFORMATION</div>
                      <div className="grid grid-cols-3 gap-4 border border-slate-900 p-2.5 text-[11px]">
                        <div>
                          <div>QUANTITY (Pair): <b>{Number(previewDoc.quantity_prs || 0).toLocaleString()} PAIR</b></div>
                          <div>NO OF CARTONS: <b>{Number(previewDoc.ctns || 0)} CTNS</b></div>
                        </div>
                        <div>
                          <div>N.W (kgs): <b>{Number(previewDoc.nw_kgs || 0).toFixed(3)} KGS</b></div>
                          <div>G.W (kgs): <b>{Number(previewDoc.gw_kgs || 0).toFixed(3)} KGS</b></div>
                        </div>
                        <div>
                          <div>VOLUME: <b>{Number(previewDoc.cbm || 0).toFixed(4)} CBM</b></div>
                        </div>
                      </div>
                    </div>

                    {/* II. DETAILS INFORMATION */}
                    <div className="space-y-3">
                      <div className="font-bold">II. DETAILS INFORMATION</div>
                      {(previewDoc.packing_blocks_json || []).length === 0 ? (
                        <div className="p-6 text-center text-red-600 bg-red-50 border border-red-200 rounded">
                          Chưa có dữ liệu Packing List (bảng <b>packing_lists</b>) cho các PO của Invoice này.
                        </div>
                      ) : (
                        (previewDoc.packing_blocks_json || []).map((blk, bIdx) => {
                          const sumCtns = (blk.rows || []).reduce((s, r) => s + Number(r.no_of_carton || 0), 0);
                          const sumPairs = (blk.rows || []).reduce((s, r) => s + Number(r.quantity_pair || 0), 0);
                          const sumNW = (blk.rows || []).reduce((s, r) => s + Number(r.total_nw_kgs || 0), 0);
                          const sumGW = (blk.rows || []).reduce((s, r) => s + Number(r.total_gw_kgs || 0), 0);
                          const sumVol = (blk.rows || []).reduce((s, r) => s + Number(r.volume_cbm || 0), 0);
                          return (
                            <div key={bIdx} className="space-y-1.5">
                              <div className="grid grid-cols-[130px_1fr] gap-y-0.5 text-[11px]">
                                <span className="font-bold">PO Number</span><span>: {blk.po_number || '-'}</span>
                                <span className="font-bold">Factory PO Number</span><span>: {(blk as any).wsv_po_number || '-'}</span>
                                <span className="font-bold">Buyer Item Number</span><span>: {blk.buyer_item_number || '-'}</span>
                                <span className="font-bold">Style Description</span><span>: {blk.style_description || '-'}</span>
                                <span className="font-bold">Color Description</span><span>: {blk.color_description || '-'}</span>
                                <span className="font-bold">Gender</span><span>: {blk.gender || 'Unisex'}</span>
                              </div>
                              <table className="w-full table-fixed border border-slate-900 border-collapse text-[10px]">
                                <thead>
                                  <tr className="bg-slate-50 leading-tight">
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[8%]">First carton #</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[8%]">Last carton #</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[6%]">Size</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[8%]">No. of carton</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[9%]">Quantity (pair)</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[8%]">N.W (kgs)</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[9%]">Total N.W (kgs)</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[8%]">G.W (kgs)</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[9%]">Total G.W (kgs)</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[9%]">Volume (cbm)</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[5%]">L(cm)</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[5%]">W(cm)</th>
                                    <th className="border border-slate-900 p-1 text-center whitespace-normal break-words w-[4%]">H(cm)</th>
                                  </tr>
                                </thead>
                                <tbody>
                                  {(blk.rows || []).map((r, rIdx) => (
                                    <tr key={rIdx}>
                                      <td className="border border-slate-900 p-1 text-center">{r.first_carton}</td>
                                      <td className="border border-slate-900 p-1 text-center">{r.last_carton}</td>
                                      <td className="border border-slate-900 p-1 text-center">{r.size}</td>
                                      <td className="border border-slate-900 p-1 text-center">{r.no_of_carton}</td>
                                      <td className="border border-slate-900 p-1 text-center">{r.quantity_pair}</td>
                                      <td className="border border-slate-900 p-1 text-center">{Number(r.nw_kgs || 0).toFixed(3)}</td>
                                      <td className="border border-slate-900 p-1 text-center">{Number(r.total_nw_kgs || 0).toFixed(3)}</td>
                                      <td className="border border-slate-900 p-1 text-center">{Number(r.gw_kgs || 0).toFixed(3)}</td>
                                      <td className="border border-slate-900 p-1 text-center">{Number(r.total_gw_kgs || 0).toFixed(3)}</td>
                                      <td className="border border-slate-900 p-1 text-center">{Number(r.volume_cbm || 0).toFixed(4)}</td>
                                      <td className="border border-slate-900 p-1 text-center">{r.length_cm || ''}</td>
                                      <td className="border border-slate-900 p-1 text-center">{r.width_cm || ''}</td>
                                      <td className="border border-slate-900 p-1 text-center">{r.height_cm || ''}</td>
                                    </tr>
                                  ))}
                                  <tr className="font-bold bg-slate-50">
                                    <td colSpan={3} className="border border-slate-900 p-1 text-left">TOTAL</td>
                                    <td className="border border-slate-900 p-1 text-center">{sumCtns}</td>
                                    <td className="border border-slate-900 p-1 text-center">{sumPairs}</td>
                                    <td className="border border-slate-900 p-1 text-center"></td>
                                    <td className="border border-slate-900 p-1 text-center">{sumNW.toFixed(3)}</td>
                                    <td className="border border-slate-900 p-1 text-center"></td>
                                    <td className="border border-slate-900 p-1 text-center">{sumGW.toFixed(3)}</td>
                                    <td className="border border-slate-900 p-1 text-center">{sumVol.toFixed(4)}</td>
                                    <td colSpan={3} className="border border-slate-900 p-1 text-center"></td>
                                  </tr>
                                </tbody>
                              </table>
                            </div>
                          );
                        })
                      )}
                    </div>

                    <div className="flex justify-between pt-4 font-bold">
                      <span>Mark &amp; Number</span>
                      <span>WHISTLING SCIF (VIETNAM) CO.,LTD</span>
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>
        </div>
      )}
      {deleteTargetDoc && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl shadow-xl border border-slate-200 w-full max-w-md overflow-hidden">
            <div className="px-5 py-4 border-b border-slate-200">
              <h3 className="text-base font-semibold text-slate-900">
                Xác nhận xóa bộ chứng từ
              </h3>
              <p className="text-sm text-slate-500 mt-1">
                Invoice: <span className="font-medium text-slate-800">{deleteTargetDoc.invoice_no}</span>
              </p>
            </div>
            <div className="p-5">
              <label className="block text-sm font-medium text-slate-700 mb-1.5">
                {isVi ? 'Lý do xóa ' : 'Delete Reason '}<span className="text-rose-500">*</span>
              </label>
              <textarea
                rows={3}
                value={deleteReason}
                onChange={(e) => setDeleteReason(e.target.value)}
                placeholder={isVi ? "Ví dụ: Tạo nhầm invoice / Cập nhật lại dữ liệu Load Plan..." : "e.g. Wrong invoice created / Updated Load Plan data..."}
                className="w-full px-3 py-2 rounded-lg border border-slate-300 focus:border-rose-500 focus:ring-1 focus:ring-rose-500 outline-none text-sm"
                autoFocus
              />
            </div>
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => { setDeleteTargetDoc(null); setDeleteReason(''); }}
                disabled={deletingDoc}
                className="px-4 py-1.5 text-sm font-medium rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-100"
              >
                Hủy
              </button>
              <button
                type="button"
                onClick={confirmDeleteDoc}
                disabled={!deleteReason.trim() || deletingDoc}
                className="px-4 py-1.5 text-sm font-semibold rounded-lg bg-rose-600 text-white hover:bg-rose-700 disabled:opacity-40 disabled:cursor-not-allowed"
              >
                {deletingDoc ? (isVi ? 'Đang xóa...' : 'Deleting...') : (isVi ? 'Xác nhận xóa' : 'Confirm Delete')}
              </button>
            </div>
          </div>
        </div>
      )}
      {showPdfModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4">
          <div className="bg-white rounded-xl shadow-xl w-full max-w-sm p-5 space-y-4">
            <h3 className="text-base font-bold text-slate-900">Export PDF ({selectedIds.length})</h3>
            <div className="space-y-2.5 text-sm text-slate-700">
              <label className="flex items-center gap-2.5 cursor-pointer">
                <input
                  type="radio"
                  name="pdfSignature"
                  checked={!pdfIncludeSignature}
                  onChange={() => setPdfIncludeSignature(false)}
                  className="w-4 h-4 accent-blue-600"
                />
                <span>Không kèm chữ ký</span>
              </label>
              <label className="flex items-center gap-2.5 cursor-pointer">
                <input
                  type="radio"
                  name="pdfSignature"
                  checked={pdfIncludeSignature}
                  onChange={() => setPdfIncludeSignature(true)}
                  className="w-4 h-4 accent-blue-600"
                />
                <span>Kèm chữ ký</span>
              </label>
            </div>
            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setShowPdfModal(false)}
                className="px-3 py-1.5 text-xs font-medium rounded-lg border border-slate-300 text-slate-600 hover:bg-slate-50"
              >
                Hủy
              </button>
              <button
                type="button"
                onClick={() => {
                  setShowPdfModal(false);
                  const picked = docs.filter((d) => selectedIds.includes(d.id));
                  if (picked.length === 1) {
                    void handleExportPdfDoc(picked[0], pdfIncludeSignature);
                    return;
                  }
                  void (async () => {
                    try {
                      const BATCH_SIZE = 3;
                      const totalBatches = Math.ceil(picked.length / BATCH_SIZE);
                      let completedCount = 0;
                      setPdfBatchProgress({
                        status: 'running',
                        totalFiles: picked.length,
                        totalBatches,
                        currentBatch: 1,
                        completedFiles: 0,
                      });
                      for (let start = 0; start < picked.length; start += BATCH_SIZE) {
                        const currentBatch = Math.floor(start / BATCH_SIZE) + 1;
                        setPdfBatchProgress({
                          status: 'running',
                          totalFiles: picked.length,
                          totalBatches,
                          currentBatch,
                          completedFiles: completedCount,
                        });
                        const batchDocs = picked.slice(start, start + BATCH_SIZE);
                        const fd = new FormData();
                        fd.append('withSignature', pdfIncludeSignature ? '1' : '0');
                        for (const doc of batchDocs) {
                          const resExcel = await downloadSingleShippingDoc(doc, true);
                          if (resExcel && 'blob' in resExcel) {
                            fd.append('files', resExcel.blob, resExcel.filename);
                          }
                        }
                        if (!fd.has('files')) continue;
                        const res = await fetch('/api/export-pdf', { method: 'POST', body: fd });
                        if (!res.ok) {
                          const err = await res.json().catch(() => ({}));
                          throw new Error(err?.error || `Batch export PDF thất bại (đợt ${currentBatch})`);
                        }
                        const data = await res.json();
                        const files = Array.isArray(data?.files) ? data.files : [];
                        for (let i = 0; i < files.length; i++) {
                          const bin = atob(files[i].base64);
                          const bytes = new Uint8Array(bin.length);
                          for (let j = 0; j < bin.length; j++) bytes[j] = bin.charCodeAt(j);
                          const blob = new Blob([bytes], { type: 'application/pdf' });
                          const url = URL.createObjectURL(blob);
                          const a = document.createElement('a');
                          a.href = url;
                          a.download = files[i].filename;
                          document.body.appendChild(a);
                          a.click();
                          a.remove();
                          setTimeout(() => URL.revokeObjectURL(url), 10_000);
                          completedCount++;
                          setPdfBatchProgress({
                            status: 'running',
                            totalFiles: picked.length,
                            totalBatches,
                            currentBatch,
                            completedFiles: completedCount,
                          });
                          if (i < files.length - 1) {
                            await new Promise((r) => setTimeout(r, 400));
                          }
                        }
                      }
                      setPdfBatchProgress({
                        status: 'done',
                        totalFiles: picked.length,
                        totalBatches,
                        currentBatch: totalBatches,
                        completedFiles: completedCount,
                      });
                    } catch (err: any) {
                      setPdfBatchProgress(null);
                      setPdfNotice({ title: 'Thông báo xuất PDF hàng loạt', message: err?.message || 'Máy chủ tạo PDF đang bận hoặc khởi động lại. Anh/chị vui lòng bấm xuất lại sau vài giây.', countdownSeconds: 10 });
                    }
                  })();
                }}
                disabled={pdfBatchProgress?.status === 'running'}
                className="px-3.5 py-1.5 text-xs font-medium rounded-lg bg-blue-600 text-white hover:bg-blue-700 disabled:opacity-50 disabled:cursor-not-allowed"
              >
                Export PDF
              </button>
            </div>
          </div>
        </div>
      )}
    
      <PdfBatchProgressModal progress={pdfBatchProgress} onClose={() => setPdfBatchProgress(null)} />
      <PdfWakeupModal notice={pdfNotice} onClose={() => setPdfNotice(null)} />
    </div>
  );
}
