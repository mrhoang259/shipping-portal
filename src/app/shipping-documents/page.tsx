'use client';
import { useAuth } from '@/components/AuthProvider';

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
                  if (picked.length === 1) {
                    void handleExportPdfDoc(picked[0], pdfIncludeSignature);
                    return;
                  }
                  void (async () => {
                    try {
                      const fd = new FormData();
                      fd.append('withSignature', pdfIncludeSignature ? '1' : '0');
                      for (const doc of picked) {
                        const resExcel = await downloadSingleShippingDoc(doc, true);
                        if (resExcel && 'blob' in resExcel) {
                          fd.append('files', resExcel.blob, resExcel.filename);
                        }
                      }
                      const res = await fetch('/api/export-pdf', { method: 'POST', body: fd });
                      if (!res.ok) {
                        const err = await res.json().catch(() => ({}));
                        throw new Error(err?.error || 'Batch export PDF thất bại');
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
                        if (i < files.length - 1) {
                          await new Promise((r) => setTimeout(r, 120));
                        }
                      }
                    } catch (err: any) {
                      alert('Lỗi xuất PDF hàng loạt: ' + (err?.message || err));
                    }
                  })();
                }}
                className="px-3.5 py-1.5 text-xs font-medium rounded-lg bg-blue-600 text-white hover:bg-blue-700"
              >
                Export PDF
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
