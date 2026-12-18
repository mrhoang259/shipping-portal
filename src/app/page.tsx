'use client';

import { loadInvoicesFromLoadPlanStorage } from '@/lib/shippingSummarySync';
import { useEffect, useState, useRef, useCallback, useMemo, memo } from 'react';
import {
  Upload,
  Download,
  Package,
  RefreshCw,
  CheckCircle2,
  AlertCircle,
  Search,
  Copy,
  X,
  Filter,
  Eye,
  EyeOff,
  ArrowRightCircle,
  RotateCcw,
  ClipboardPaste,
  Ban,
  Trash2,
  FileSpreadsheet,
} from 'lucide-react';
import { supabase, ShippingRecord, SIZE_COLUMNS, calcTotalFob, calcNexusInvoice } from '@/lib/supabase';
import {
  parseTotalBalance,
  diffTotalBalance,
  DiffItem,
  parsePackingListWithSizes,
  exportShippingSummary,
  formatSwedMonth,
  formatDateDisplay,
  subtractWorkingDays,
} from '@/lib/excelParsers';

const ALL_HEADERS: string[] = [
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

const SZ_START = 13;
const SZ_END = 13 + SIZE_COLUMNS.length;
const REMARK_COL_IDX = SZ_END + 20;
const BLANK_KEY = '__BLANK__';
const CHECK_COL_WIDTH = 46;
const FREEZE_END_COL = 6;

const COL_WIDTH_PX: Record<number, number> = {
  0: 84,
  1: 115,
  2: 110,
  3: 115,
  4: 115,
  5: 115,
  6: 140,
  7: 105,
  8: 90,
  9: 86,
  10: 175,
  11: 70,
  12: 74,
  [SZ_END]: 78,
  [SZ_END + 1]: 62,
  [SZ_END + 2]: 76,
  [SZ_END + 3]: 76,
  [SZ_END + 4]: 68,
  [SZ_END + 5]: 110,
  [SZ_END + 6]: 110,
  [SZ_END + 7]: 110,
  [SZ_END + 8]: 80,
  [SZ_END + 9]: 88,
  [SZ_END + 10]: 78,
  [SZ_END + 11]: 94,
  [SZ_END + 12]: 88,
  [SZ_END + 13]: 105,
  [SZ_END + 14]: 95,
  [SZ_END + 15]: 68,
  [SZ_END + 16]: 82,
  [SZ_END + 17]: 76,
  [SZ_END + 18]: 82,
  [SZ_END + 19]: 240,
  [REMARK_COL_IDX]: 180,
};

function getColWidthPx(origIdx: number): number {
  if (origIdx >= SZ_START && origIdx < SZ_END) return 48;
  return COL_WIDTH_PX[origIdx] ?? 105;
}

const EDITABLE_FIELD_MAP: Record<number, { field: keyof ShippingRecord; type: 'text' | 'number' | 'date'; label: string }> = {
  1: { field: 'invoice_number', type: 'text', label: 'Invoice number' },
  2: { field: 'invoice_date', type: 'date', label: 'Invoice date' },
  3: { field: 'customer_po_number', type: 'text', label: 'Customer PO Number' },
  5: { field: 'buyer_item_number', type: 'text', label: 'Buyer Item Number' },
  6: { field: 'color_description', type: 'text', label: 'Color Description' },
  7: { field: 'destination_country', type: 'text', label: 'Destination Country' },
  8: { field: 'warehouse_code', type: 'text', label: 'Warehouse Code' },
  9: { field: 'shipment_method', type: 'text', label: 'Shipment method' },
  10: { field: 'style_description', type: 'text', label: 'Style Description' },
  11: { field: 'gender', type: 'text', label: 'Gender' },
  12: { field: 'order_type', type: 'text', label: 'Order Type' },
  [SZ_END + 1]: { field: 'ctns', type: 'number', label: 'CTNS' },
  [SZ_END + 2]: { field: 'nw_kgs', type: 'number', label: 'N.W (kgs)' },
  [SZ_END + 3]: { field: 'gw_kgs', type: 'number', label: 'G.W (kgs)' },
  [SZ_END + 4]: { field: 'cbm', type: 'number', label: 'CBM' },
  [SZ_END + 5]: { field: 'crd', type: 'date', label: 'Cargo ready date (CRD)' },
  [SZ_END + 6]: { field: 'ship_window_end_date', type: 'date', label: 'Ship Window End Date' },
  [SZ_END + 7]: { field: 'actual_ship_date', type: 'date', label: 'Actual Ship Date' },
  [SZ_END + 8]: { field: 'unit_price_usd', type: 'number', label: 'Unit price (usd)' },
  [SZ_END + 10]: { field: 'extra_cost_usd', type: 'number', label: 'Extra cost (usd)' },
  [SZ_END + 12]: { field: 'received_amount_usd', type: 'number', label: 'Received amount (usd)' },
  [SZ_END + 13]: { field: 'payment_status', type: 'text', label: 'Payment status' },
  [SZ_END + 14]: { field: 'hts_code', type: 'text', label: 'HTS Code' },
  [SZ_END + 15]: { field: 'season', type: 'text', label: 'Season' },
  [SZ_END + 16]: { field: 'po_category', type: 'text', label: 'PO Category' },
  [SZ_END + 17]: { field: 'vendor_name', type: 'text', label: 'Vendor name' },
  [SZ_END + 18]: { field: 'buyer_name', type: 'text', label: 'Buyer Name' },
  [SZ_END + 19]: { field: 'final_destination_nxs', type: 'text', label: 'Final destination_Nxs' },
  [REMARK_COL_IDX]: { field: 'remark', type: 'text', label: 'Remark' },
};

function getEffectiveInvoiceDate(r: ShippingRecord): string {
  return r.invoice_date || subtractWorkingDays(r.ship_window_end_date, 4) || '';
}

function getCellText(r: ShippingRecord, colIdx: number): string {
  if (colIdx >= SZ_START && colIdx < SZ_END) {
    const sz = SIZE_COLUMNS[colIdx - SZ_START];
    return r.sizes?.[sz] !== undefined ? String(r.sizes[sz]) : '';
  }
  const map: Record<number, string> = {
    0: formatSwedMonth(r.ship_window_end_date) ?? r.swed_month ?? '',
    1: r.invoice_number ?? '',
    2: formatDateDisplay(getEffectiveInvoiceDate(r)),
    3: r.customer_po_number ?? '',
    4: r.factory_po_number ?? '',
    5: r.buyer_item_number ?? '',
    6: r.color_description ?? '',
    7: r.destination_country ?? '',
    8: r.warehouse_code ?? '',
    9: r.shipment_method ?? '',
    10: r.style_description ?? '',
    11: r.gender ?? '',
    12: r.order_type ?? '',
    [SZ_END]: String(r.quantity_prs ?? 0),
    [SZ_END + 1]: r.ctns !== null && r.ctns !== undefined ? String(r.ctns) : '',
    [SZ_END + 2]: r.nw_kgs !== null && r.nw_kgs !== undefined ? Number(r.nw_kgs).toFixed(2) : '',
    [SZ_END + 3]: r.gw_kgs !== null && r.gw_kgs !== undefined ? Number(r.gw_kgs).toFixed(2) : '',
    [SZ_END + 4]: r.cbm !== null && r.cbm !== undefined ? Number(r.cbm).toFixed(3) : '',
    [SZ_END + 5]: formatDateDisplay(r.crd),
    [SZ_END + 6]: formatDateDisplay(r.ship_window_end_date),
    [SZ_END + 7]: formatDateDisplay(r.actual_ship_date),
    [SZ_END + 8]: String(r.unit_price_usd ?? 0),
    [SZ_END + 9]: String(calcTotalFob(r)),
    [SZ_END + 10]: String(r.extra_cost_usd ?? 0),
    [SZ_END + 11]: String(calcNexusInvoice(r)),
    [SZ_END + 12]: String(r.received_amount_usd ?? 0),
    [SZ_END + 13]: r.payment_status ?? '',
    [SZ_END + 14]: r.hts_code ?? '',
    [SZ_END + 15]: r.season ?? '',
    [SZ_END + 16]: r.po_category ?? '',
    [SZ_END + 17]: r.vendor_name ?? 'WSV',
    [SZ_END + 18]: r.buyer_name ?? '',
    [SZ_END + 19]: r.final_destination_nxs ?? '',
    [REMARK_COL_IDX]: r.remark ?? '',
  };
  return map[colIdx] ?? '';
}

interface ShippingRowProps {
  r: ShippingRecord;
  rIdx: number;
  isChecked: boolean;
  editingColIdx: number | null;
  visibleColIndices: number[];
  stickyLeftMap: Record<number, number>;
  onToggle: (fpo: string, rowIdx: number, shiftKey: boolean) => void;
  onStartEdit: (fpo: string, origIdx: number) => void;
  onCancelEdit: () => void;
  onRequestEdit: (r: ShippingRecord, origIdx: number, rawVal: string) => void;
  onCellMouseDown: (r: number, visualC: number, e: React.MouseEvent) => void;
  onCellMouseEnter: (r: number, visualC: number) => void;
  onOpenPoModal: (row: ShippingRecord) => void;
  activeColIdx?: number | null;
}

const ShippingRow = memo(function ShippingRow({
  r,
  rIdx,
  isChecked,
  editingColIdx,
  visibleColIndices,
  stickyLeftMap,
  onToggle,
  onOpenPoModal,

  onStartEdit,
  onCancelEdit,
  onRequestEdit,
  onCellMouseDown,
  onCellMouseEnter,
}: ShippingRowProps) {
  const rowBg = isChecked ? 'bg-blue-50' : 'bg-white';

  return (
    <tr className={`group hover:bg-slate-50 ${isChecked ? 'bg-blue-50/70' : ''}`}>
      <td
        onMouseDown={(e) => {
          e.preventDefault();
          onToggle(r.factory_po_number, rIdx, e.shiftKey);
        }}
        style={{ width: CHECK_COL_WIDTH, minWidth: CHECK_COL_WIDTH, left: 0 }}
        className={`p-1 border-b border-r border-slate-200 text-center sticky z-10 cursor-pointer ${rowBg} group-hover:bg-slate-50`}
      >
        <input
          type="checkbox"
          className="w-4 h-4 accent-blue-600 pointer-events-none"
          checked={isChecked}
          readOnly
        />
      </td>

      {visibleColIndices.map((origIdx, visualIdx) => {
        const isSize = origIdx >= SZ_START && origIdx < SZ_END;
        const isFrozen = origIdx <= FREEZE_END_COL;
        const w = getColWidthPx(origIdx);
        const editMeta = EDITABLE_FIELD_MAP[origIdx];
        const isEditing = editingColIdx === origIdx && Boolean(editMeta);

        const frozenStyle: React.CSSProperties = isFrozen
          ? { left: stickyLeftMap[origIdx], width: w, minWidth: w, maxWidth: w }
          : { width: w, minWidth: w, maxWidth: w };

        const frozenClass = isFrozen
          ? `sticky z-10 ${rowBg} group-hover:bg-slate-50 ${
              origIdx === FREEZE_END_COL ? 'shadow-[2px_0_4px_-2px_rgba(0,0,0,0.18)]' : ''
            }`
          : '';

        if (isEditing && editMeta) {
          const defaultVal =
            origIdx === 2
              ? getEffectiveInvoiceDate(r)
              : r[editMeta.field] !== null && r[editMeta.field] !== undefined
              ? String(r[editMeta.field])
              : '';
          return (
            <td
              key={origIdx}
              style={frozenStyle}
              className={`p-0 border-b border-r border-slate-200 bg-white ${frozenClass}`}
            >
              <input
                type={editMeta.type}
                autoFocus
                defaultValue={defaultVal}
                onBlur={(e) => {
                  const val = e.target.value;
                  onCancelEdit();
                  onRequestEdit(r, origIdx, val);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') (e.target as HTMLInputElement).blur();
                  if (e.key === 'Escape') onCancelEdit();
                }}
                className={`w-full h-full px-1.5 py-1 border border-blue-500 focus:outline-none text-[11px] bg-white ${
                  editMeta.type === 'number' ? 'text-right' : ''
                }`}
              />
            </td>
          );
        }

        const val = getCellText(r, origIdx);
        const isNumeric =
          origIdx === SZ_END ||
          origIdx === SZ_END + 1 ||
          origIdx === SZ_END + 2 ||
          origIdx === SZ_END + 3 ||
          origIdx === SZ_END + 4 ||
          origIdx === SZ_END + 8 ||
          origIdx === SZ_END + 9 ||
          origIdx === SZ_END + 10 ||
          origIdx === SZ_END + 11 ||
          origIdx === SZ_END + 12;
        const isCentered = origIdx === 0 || isSize;

        return (
          <td
            key={origIdx}
            style={frozenStyle}
            data-col={visualIdx}
            onMouseDown={(e) => { handleInstantHighlight(e, visualIdx); onCellMouseDown(rIdx, visualIdx, e); }}
            onMouseEnter={() => onCellMouseEnter(rIdx, visualIdx)}
            onDoubleClick={() => {
              if (editMeta) onStartEdit(r.factory_po_number, origIdx);
            }}
            title={editMeta ? `${val} (Double-click to edit)` : val}
            className={`p-1.5 border-b border-r border-slate-200 whitespace-nowrap truncate ${frozenClass} ${
              editMeta ? 'cursor-text' : 'cursor-cell'
            } ${origIdx === 0 ? 'font-mono' : ''} ${
              isCentered ? 'text-center' : isNumeric ? 'text-right' : ''
            } ${origIdx === 4 ? 'font-semibold' : ''} ${
              origIdx === SZ_END + 11 ? 'font-semibold text-blue-700' : ''
            }`}
          >
            {origIdx === 4 ? (
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  onOpenPoModal(r);
                }}
                className="text-blue-700 hover:underline font-semibold cursor-pointer"
                title="Bấm để xem & sửa chi tiết Factory PO (Zoom tới 500%)"
              >
                {val}
              </button>
            ) : (
              val
            )}
          </td>
        );
      })}
    </tr>
  );
});

  const handleInstantHighlight = (e: React.MouseEvent<HTMLTableCellElement>, colIdx: number) => {
    const td = e.currentTarget;
    const tr = td.parentElement;
    const table = td.closest('table');
    if (!table || !tr) return;
    // Xoa highlight cu
    table.querySelectorAll('.hl-row').forEach((el) => el.classList.remove('hl-row'));
    table.querySelectorAll('.hl-col').forEach((el) => el.classList.remove('hl-col'));
    table.querySelectorAll('.hl-cell').forEach((el) => el.classList.remove('hl-cell'));
    // To dong (dam hon)
    tr.classList.add('hl-row');
    // To cot (nhat hon)
    table.querySelectorAll(`td[data-col="${colIdx}"]`).forEach((el) => el.classList.add('hl-col'));
    // To o giao diem
    td.classList.add('hl-cell');
  };

export default function ShippingSummaryPage() {
  const [records, setRecords] = useState<ShippingRecord[]>([]);
  const [selectedPoModal, setSelectedPoModal] = useState<ShippingRecord | null>(null);
  const [poModalZoom, setPoModalZoom] = useState<number>(100);
  const [poModalSaving, setPoModalSaving] = useState<boolean>(false);
  const [activeCellPos, setActiveCellPos] = useState<{ rIdx: number; cIdx: number } | null>(null);
  const [loading, setLoading] = useState(true);
  const [loadingLoadPlan, setLoadingLoadPlan] = useState(false);
  const [activeTab, setActiveTab] = useState<'summary' | 'shipped' | 'cancelled'>('summary');
  const [search, setSearch] = useState('');
  const [hideInvoice, setHideInvoice] = useState(false);
  const [hideSizes, setHideSizes] = useState(false);
  const [statusMsg, setStatusMsg] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  const [showPasteModal, setShowPasteModal] = useState(false);
  const [pasteText, setPasteText] = useState('');
  const [pastedPoList, setPastedPoList] = useState<string[]>([]);

  const [checkedPOs, setCheckedPOs] = useState<Set<string>>(new Set());
  const [processingPOs, setProcessingPOs] = useState(false);
  const lastCheckedIdxRef = useRef<number | null>(null);

  const [editingCell, setEditingCell] = useState<{ fpo: string; colIdx: number } | null>(null);

  const [reasonModal, setReasonModal] = useState<{ action: 'cancel' | 'delete' } | null>(null);
  const [reasonText, setReasonText] = useState('');

  const [editConfirm, setEditConfirm] = useState<{
    fpo: string;
    field: keyof ShippingRecord;
    label: string;
    oldVal: string;
    newValRaw: string;
    newValParsed: string | number | null;
  } | null>(null);

  const [colFilters, setColFilters] = useState<Record<number, string[]>>({});
  const [filterPopup, setFilterPopup] = useState<{ colIdx: number; top: number; left: number } | null>(null);
  const [popupSearch, setPopupSearch] = useState('');
  const [popupTempSelected, setPopupTempSelected] = useState<Set<string>>(new Set());

  const [diffItems, setDiffItems] = useState<DiffItem[] | null>(null);
  const [selectedPOs, setSelectedPOs] = useState<Record<string, boolean>>({});
  const [savingDiff, setSavingDiff] = useState(false);

  const visibleColIndices = useMemo(() => {
    const arr: number[] = [];
    for (let i = 0; i < ALL_HEADERS.length; i++) {
      if (hideInvoice && (i === 1 || i === 2)) continue;
      if (hideSizes && i >= SZ_START && i < SZ_END) continue;
      arr.push(i);
    }
    return arr;
  }, [hideInvoice, hideSizes]);

  const stickyLeftMap = useMemo(() => {
    const map: Record<number, number> = {};
    let acc = CHECK_COL_WIDTH;
    for (const origIdx of visibleColIndices) {
      if (origIdx <= FREEZE_END_COL) {
        map[origIdx] = acc;
        acc += getColWidthPx(origIdx);
      }
    }
    return map;
  }, [visibleColIndices]);

  const tableRef = useRef<HTMLTableElement>(null);
  const selRef = useRef<{ start: { r: number; c: number } | null; end: { r: number; c: number } | null }>({
    start: null,
    end: null,
  });
  const isDraggingRef = useRef(false);
  const [hasSelection, setHasSelection] = useState(false);

  const tbInputRef = useRef<HTMLInputElement>(null);
  const plInputRef = useRef<HTMLInputElement>(null);

  const handleSavePoModal = async () => {
    if (!selectedPoModal) return;
    setPoModalSaving(true);
    const { id, factory_po_number, ...editableFields } = selectedPoModal as any;    const balanceOrder = (diffItems || []).map((d: any) => d.factory_po_number).filter(Boolean);
    if (balanceOrder.length > 0 && typeof window !== 'undefined') {
      localStorage.setItem('tb_sort_order', JSON.stringify(balanceOrder));
    }


    const { error } = await supabase
      .from('shipping_summary')
      .update(editableFields)
      .eq('factory_po_number', factory_po_number);
    setPoModalSaving(false);
    if (error) {
      showToast('err', `Lỗi lưu: ${error.message}`);
    } else {
      setRecords((prev) =>
        prev.map((r) =>
          r.factory_po_number === factory_po_number ? selectedPoModal : r
        )
      );
      showToast('ok', `Đã lưu PO ${factory_po_number}`);
      setSelectedPoModal(null);
    }
  };

  const showToast = useCallback((type: 'ok' | 'err', text: string) => {
    setStatusMsg({ type, text });
    if (type === 'ok') {
      setTimeout(() => {
        setStatusMsg((prev) => (prev?.text === text ? null : prev));
      }, 2500);
    }
  }, []);

  const loadData = async () => {
    let hasCache = false;
    if (typeof window !== 'undefined') {
      try {
        const cached = localStorage.getItem('shipping_summary_cache');
        if (cached) {
          const parsed = JSON.parse(cached) as ShippingRecord[];
          if (Array.isArray(parsed) && parsed.length > 0) {
            setRecords(parsed);
            setLoading(false);
            hasCache = true;
          }
        }
      } catch {}
    }
    if (!hasCache) setLoading(true);
    const { data, error } = await supabase
      .from('shipping_summary')
      .select('*')
      .order('id', { ascending: true });
    if (error) {
      showToast('err', `Error: ${error.message}`);
    } else {
      const freshRows = (data as ShippingRecord[]) || [];
      setRecords(freshRows);
      if (typeof window !== 'undefined') {
        try {
          localStorage.setItem('shipping_summary_cache', JSON.stringify(freshRows));
        } catch {}
      }

    }
    setLoading(false);
  };

  useEffect(() => {
    loadData();
  }, []);

  useEffect(() => {
    selRef.current = { start: null, end: null };
    setHasSelection(false);
  }, [hideInvoice, hideSizes, activeTab]);

  useEffect(() => {
    setCheckedPOs(new Set());
    setEditingCell(null);
    lastCheckedIdxRef.current = null;
  }, [activeTab]);

  const summaryCount = useMemo(
    () => records.filter((r) => r.old_swed !== 'Shipped' && r.old_swed !== 'Cancelled').length,
    [records]
  );
  const shippedCount = useMemo(
    () => records.filter((r) => r.old_swed === 'Shipped').length,
    [records]
  );
  const cancelledCount = useMemo(
    () => records.filter((r) => r.old_swed === 'Cancelled').length,
    [records]
  );

    const tabRecords = useMemo(() => {
    let base = records;
    if (typeof window !== 'undefined') {
      try {
        const rawOrder = localStorage.getItem('tb_sort_order');
        if (rawOrder) {
          const orderList: string[] = JSON.parse(rawOrder);
          const orderMap = new Map(orderList.map((po, idx) => [po, idx]));
          base = [...records].sort((a, b) => {
            const idxA = orderMap.has(a.factory_po_number) ? orderMap.get(a.factory_po_number)! : 999999;
            const idxB = orderMap.has(b.factory_po_number) ? orderMap.get(b.factory_po_number)! : 999999;
            return idxA - idxB;
          });
        }
      } catch {}
    }
    if (activeTab === 'shipped') return base.filter((r) => r.old_swed === 'Shipped');
    if (activeTab === 'cancelled') return base.filter((r) => r.old_swed === 'Cancelled');
    return base.filter((r) => r.old_swed !== 'Shipped' && r.old_swed !== 'Cancelled');
  }, [records, activeTab]);

  const popupUniqueValues = useMemo(() => {
    if (!filterPopup) return [];
    const set = new Set<string>();
    for (const r of tabRecords) {
      const val = getCellText(r, filterPopup.colIdx).trim();
      set.add(val === '' ? BLANK_KEY : val);
    }
    return Array.from(set).sort((a, b) => {
      if (a === BLANK_KEY) return 1;
      if (b === BLANK_KEY) return -1;
      return a.localeCompare(b, undefined, { numeric: true });
    });
  }, [tabRecords, filterPopup]);

  const visiblePopupVals = useMemo(() => {
    const raw = popupSearch.trim().toLowerCase();
    if (!raw) return popupUniqueValues;
    const tokens = raw
      .split(/[\r\n\t,]+/)
      .map((t) => t.trim())
      .filter(Boolean);

    return popupUniqueValues.filter((v) => {
      const label = v === BLANK_KEY ? '(trống)' : v.toLowerCase();
      return tokens.some((tok) => label.includes(tok));
    });
  }, [popupUniqueValues, popupSearch]);

  const openColumnFilter = (colIdx: number, e: React.MouseEvent<HTMLButtonElement>) => {
    e.stopPropagation();
    const rect = e.currentTarget.getBoundingClientRect();
    const popupWidth = 250;
    const left = Math.min(rect.left, window.innerWidth - popupWidth - 16);
    const top = Math.min(rect.bottom + 4, window.innerHeight - 360);

    const allVals = new Set<string>();
    for (const r of tabRecords) {
      const val = getCellText(r, colIdx).trim();
      allVals.add(val === '' ? BLANK_KEY : val);
    }

    const existingFilter = colFilters[colIdx];
    setPopupTempSelected(existingFilter ? new Set(existingFilter) : allVals);
    setPopupSearch('');
    setFilterPopup({ colIdx, top: Math.max(8, top), left: Math.max(8, left) });
  };

  const applyPopupFilter = () => {
    if (!filterPopup) return;
    const hasSearch = popupSearch.trim() !== '';

    const finalSet = hasSearch
      ? new Set(visiblePopupVals.filter((v) => popupTempSelected.has(v)))
      : popupTempSelected;

    const effectiveValues =
      hasSearch && finalSet.size === 0 ? visiblePopupVals : Array.from(finalSet);

    if (!hasSearch && effectiveValues.length === popupUniqueValues.length) {
      setColFilters((prev) => {
        const next = { ...prev };
        delete next[filterPopup.colIdx];
        return next;
      });
    } else {
      setColFilters((prev) => ({
        ...prev,
        [filterPopup.colIdx]: effectiveValues,
      }));
    }
    setFilterPopup(null);
  };

  const clearColumnFilter = (colIdx: number) => {
    setColFilters((prev) => {
      const next = { ...prev };
      delete next[colIdx];
      return next;
    });
    setFilterPopup(null);
  };

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    const activeEntries = Object.entries(colFilters);

    return tabRecords.filter((r) => {
      if (pastedPoList.length > 0) {
        const fpo = r.factory_po_number.toLowerCase();
        const cpo = (r.customer_po_number || '').toLowerCase();
        const matchList = pastedPoList.some(
          (tok) => fpo === tok || cpo === tok || fpo.includes(tok) || cpo.includes(tok)
        );
        if (!matchList) return false;
      }

      if (q) {
        const hit =
          r.factory_po_number.toLowerCase().includes(q) ||
          (r.customer_po_number || '').toLowerCase().includes(q) ||
          (r.invoice_number || '').toLowerCase().includes(q) ||
          (r.destination_country || '').toLowerCase().includes(q);
        if (!hit) return false;
      }
      for (const [colIdxStr, allowedArr] of activeEntries) {
        const colIdx = Number(colIdxStr);
        const val = getCellText(r, colIdx).trim();
        const key = val === '' ? BLANK_KEY : val;
        if (!allowedArr.includes(key)) return false;
      }
      return true;
    });
  }, [tabRecords, search, colFilters, pastedPoList]);

  const activeFilterCount = Object.keys(colFilters).length + (pastedPoList.length > 0 ? 1 : 0);

  const allFilteredChecked =
    filtered.length > 0 && filtered.every((r) => checkedPOs.has(r.factory_po_number));

  const toggleCheckAll = () => {
    if (allFilteredChecked) {
      const next = new Set(checkedPOs);
      filtered.forEach((r) => next.delete(r.factory_po_number));
      setCheckedPOs(next);
    } else {
      const next = new Set(checkedPOs);
      filtered.forEach((r) => next.add(r.factory_po_number));
      setCheckedPOs(next);
    }
  };

  const toggleCheckOne = useCallback(
    (fpo: string, rowIdx: number, shiftKey = false) => {
      setCheckedPOs((prev) => {
        const next = new Set(prev);
        if (shiftKey && lastCheckedIdxRef.current !== null && lastCheckedIdxRef.current !== rowIdx) {
          const start = Math.min(lastCheckedIdxRef.current, rowIdx);
          const end = Math.max(lastCheckedIdxRef.current, rowIdx);
          const shouldCheck = !prev.has(fpo);
          for (let i = start; i <= end; i++) {
            const target = filtered[i]?.factory_po_number;
            if (!target) continue;
            if (shouldCheck) next.add(target);
            else next.delete(target);
          }
        } else {
          if (next.has(fpo)) next.delete(fpo);
          else next.add(fpo);
        }
        lastCheckedIdxRef.current = rowIdx;
        return next;
      });
    },
    [filtered]
  );

  const handleStartEdit = useCallback((fpo: string, colIdx: number) => {
    setEditingCell({ fpo, colIdx });
  }, []);

  const handleCancelEdit = useCallback(() => {
    setEditingCell(null);
  }, []);

  const applyPastedList = () => {
    const tokens = pasteText
      .split(/[\r\n\t,;]+/)
      .map((t) => t.trim().toLowerCase())
      .filter(Boolean);
    setPastedPoList(Array.from(new Set(tokens)));
    setShowPasteModal(false);
  };

  const moveSelectedPOs = async (target: 'shipped' | 'summary') => {
    const poList = Array.from(checkedPOs);
    if (poList.length === 0) return;
    setProcessingPOs(true);

    const newVal = target === 'shipped' ? 'Shipped' : null;
    const { error } = await supabase
      .from('shipping_summary')
      .update({ old_swed: newVal, updated_at: new Date().toISOString() })
      .in('factory_po_number', poList);

    if (error) {
      showToast('err', `Error: ${error.message}`);
    } else {
      setRecords((prev) =>
        prev.map((r) => (checkedPOs.has(r.factory_po_number) ? { ...r, old_swed: newVal } : r))
      );
      setCheckedPOs(new Set());
      showToast('ok', target === 'shipped' ? `Moved ${poList.length} PO` : `Restored ${poList.length} PO`);
    }
    setProcessingPOs(false);
  };

  const confirmReasonAction = async () => {
    if (!reasonModal) return;
    const reason = reasonText.trim();
    if (!reason) return;
    const poList = Array.from(checkedPOs);
    if (poList.length === 0) return;

    setProcessingPOs(true);

    if (reasonModal.action === 'cancel') {
      const updates = poList.map((fpo) => {
        const current = records.find((r) => r.factory_po_number === fpo);
        const newRemark = current?.remark
          ? `${current.remark} | [CANCEL] ${reason}`
          : `[CANCEL] ${reason}`;
        return supabase
          .from('shipping_summary')
          .update({
            old_swed: 'Cancelled',
            remark: newRemark,
            updated_at: new Date().toISOString(),
          })
          .eq('factory_po_number', fpo);
      });

      const results = await Promise.all(updates);
      const errRes = results.find((res) => res.error);
      if (errRes?.error) {
        showToast('err', `Error: ${errRes.error.message}`);
      } else {
        setRecords((prev) =>
          prev.map((r) => {
            if (!checkedPOs.has(r.factory_po_number)) return r;
            const newRemark = r.remark
              ? `${r.remark} | [CANCEL] ${reason}`
              : `[CANCEL] ${reason}`;
            return { ...r, old_swed: 'Cancelled', remark: newRemark };
          })
        );
        setCheckedPOs(new Set());
        showToast('ok', `Cancelled ${poList.length} PO`);
      }
    } else {
      const { error } = await supabase
        .from('shipping_summary')
        .delete()
        .in('factory_po_number', poList);

      if (error) {
        showToast('err', `Error: ${error.message}`);
      } else {
        setRecords((prev) => prev.filter((r) => !checkedPOs.has(r.factory_po_number)));
        setCheckedPOs(new Set());
        showToast('ok', `Deleted ${poList.length} PO`);
      }
    }

    setReasonModal(null);
    setReasonText('');
    setProcessingPOs(false);
  };

  const requestFieldEdit = useCallback(
    (r: ShippingRecord, origIdx: number, rawInputVal: string) => {
      const meta = EDITABLE_FIELD_MAP[origIdx];
      if (!meta) return;

      const currentStr = origIdx === 2
        ? getEffectiveInvoiceDate(r)
        : String(r[meta.field] ?? '');
      const newStr = rawInputVal.trim();

      if (newStr === currentStr.trim()) return;

      let parsed: string | number | null;
      if (meta.type === 'number') {
        parsed = newStr === '' ? null : Number(newStr);
        if (parsed !== null && !Number.isFinite(parsed)) return;
      } else {
        parsed = newStr === '' ? null : newStr;
      }

      setEditConfirm({
        fpo: r.factory_po_number,
        field: meta.field,
        label: meta.label,
        oldVal: currentStr || '(empty)',
        newValRaw: newStr || '(empty)',
        newValParsed: parsed,
      });
    },
    []
  );

  const applyConfirmedEdit = async () => {
    if (!editConfirm) return;
    const { fpo, field, newValParsed } = editConfirm;
    setEditConfirm(null);

    const { error } = await supabase
      .from('shipping_summary')
      .update({ [field]: newValParsed, updated_at: new Date().toISOString() })
      .eq('factory_po_number', fpo);

    if (error) {
      showToast('err', `Error: ${error.message}`);
    } else {
      setRecords((prev) =>
        prev.map((r) => (r.factory_po_number === fpo ? { ...r, [field]: newValParsed } : r))
      );
      showToast('ok', 'Saved!');
    }
  };

 const handleLoadInvoiceFromLoadPlan = async () => {
    setLoadingLoadPlan(true);
    try {
      // Đọc dữ liệu từ localStorage của Load Plan và khớp theo khóa kép (Factory PO + Quantity)
      const result = loadInvoicesFromLoadPlanStorage(records as unknown as Record<string, unknown>[]);

      if (result.matchedCount === 0) {
        showToast(
          'err',
          'Không tìm thấy dữ liệu khớp từ Load Plan. Anh hãy mở trang Load Plan và Import file trước khi Load Invoice.'
        );
        return;
      }

      // Cập nhật giao diện ngay lập tức
      setRecords(result.updatedRows as unknown as ShippingRecord[]);

      // Tìm các dòng có thay đổi số Invoice để lưu đồng bộ lên Supabase
      const updates: PromiseLike<unknown>[] = [];
      for (let i = 0; i < records.length; i++) {
        const oldInv = String(records[i].invoice_number ?? '').trim();
        const newInv = String(result.updatedRows[i]?.invoice_number ?? '').trim();
        if (newInv && newInv !== oldInv) {
          updates.push(
            supabase
              .from('shipping_summary')
              .update({
                invoice_number: newInv,
                updated_at: new Date().toISOString(),
              })
              .eq('factory_po_number', records[i].factory_po_number)
          );
        }
      }

      if (updates.length > 0) {
        await Promise.all(updates);
        showToast(
          'ok',
          `Đã Load Invoice thành công: khớp ${result.matchedCount} dòng, cập nhật & lưu ${updates.length} số Invoice mới!`
        );
      } else {
        showToast(
          'ok',
          `Đã khớp ${result.matchedCount} dòng từ Load Plan (không có số Invoice mới nào cần cập nhật).`
        );
      }
    } catch (err: unknown) {
      showToast('err', err instanceof Error ? err.message : 'Lỗi Load Invoice từ Load Plan');
    } finally {
      setLoadingLoadPlan(false);
    }
  };

  const paintSelection = useCallback(() => {
    const table = tableRef.current;
    if (!table) return;
    const { start, end } = selRef.current;

    const prev = table.querySelectorAll('.cell-selected');
    prev.forEach((el) =>
      el.classList.remove('cell-selected', 'bg-blue-100', 'ring-1', 'ring-inset', 'ring-blue-400')
    );

    if (!start || !end) return;

    const rMin = Math.min(start.r, end.r);
    const rMax = Math.max(start.r, end.r);
    const cMin = Math.min(start.c, end.c);
    const cMax = Math.max(start.c, end.c);

    if (rMin <= -1 && rMax >= -1 && table.tHead?.rows[0]) {
      const headerRow = table.tHead.rows[0];
      for (let c = cMin; c <= cMax; c++) {
        const th = headerRow.cells[c + 1];
        if (th) {
          th.classList.add('cell-selected', 'bg-blue-100', 'ring-1', 'ring-inset', 'ring-blue-400');
        }
      }
    }

    const tbody = table.tBodies[0];
    if (!tbody) return;
    for (let r = Math.max(0, rMin); r <= rMax; r++) {
      const row = tbody.rows[r];
      if (!row) continue;
      for (let c = cMin; c <= cMax; c++) {
        const cell = row.cells[c + 1];
        if (cell) {
          cell.classList.add('cell-selected', 'bg-blue-100', 'ring-1', 'ring-inset', 'ring-blue-400');
        }
      }
    }
  }, []);

  const copySelectedRange = useCallback(async () => {
    const { start, end } = selRef.current;
    if (!start || !end) return;
    const rMin = Math.min(start.r, end.r);
    const rMax = Math.max(start.r, end.r);
    const cMin = Math.min(start.c, end.c);
    const cMax = Math.max(start.c, end.c);

    const lines: string[] = [];

    if (rMin <= -1 && rMax >= -1) {
      const hCols: string[] = [];
      for (let c = cMin; c <= cMax; c++) {
        const origIdx = visibleColIndices[c];
        hCols.push(ALL_HEADERS[origIdx] ?? '');
      }
      lines.push(hCols.join('\t'));
    }

    for (let r = Math.max(0, rMin); r <= rMax; r++) {
      const rowData = filtered[r];
      if (!rowData) continue;
      const cols: string[] = [];
      for (let c = cMin; c <= cMax; c++) {
        const origIdx = visibleColIndices[c];
        cols.push(getCellText(rowData, origIdx));
      }
      lines.push(cols.join('\t'));
    }

    try {
      await navigator.clipboard.writeText(lines.join('\n'));
      showToast('ok', 'Copied!');
    } catch {
      showToast('err', 'Copy failed');
    }
  }, [filtered, visibleColIndices, showToast]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c' && selRef.current.start && selRef.current.end) {
        const tag = (document.activeElement?.tagName || '').toLowerCase();
        if (tag === 'input' || tag === 'textarea') return;
        e.preventDefault();
        copySelectedRange();
      }
      if (e.key === 'Escape') {
        setFilterPopup(null);
        setShowPasteModal(false);
        setReasonModal(null);
        setEditConfirm(null);
        setEditingCell(null);
      }
    };
    const onMouseUp = () => {
      isDraggingRef.current = false;
    };
    window.addEventListener('keydown', onKeyDown);
    window.addEventListener('mouseup', onMouseUp);
    return () => {
      window.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('mouseup', onMouseUp);
    };
  }, [copySelectedRange]);

  const handleCellMouseDown = useCallback(
    (r: number, visualC: number, e: React.MouseEvent) => {
      const tag = (e.target as HTMLElement).tagName.toLowerCase();
      if (tag === 'input' || tag === 'button') return;
      if (e.shiftKey && selRef.current.start) {
        selRef.current.end = { r, c: visualC };
      } else {
        selRef.current = { start: { r, c: visualC }, end: { r, c: visualC } };
        isDraggingRef.current = true;
      }
      setHasSelection(true);
      paintSelection();
    },
    [paintSelection]
  );

  const handleCellMouseEnter = useCallback(
    (r: number, visualC: number) => {
      if (!isDraggingRef.current) return;
      selRef.current.end = { r, c: visualC };
      paintSelection();
    },
    [paintSelection]
  );

  const handleTotalBalanceUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = await parseTotalBalance(file);
      const diffs = diffTotalBalance(parsed, records);
      setDiffItems(diffs);
      const initSelect: Record<string, boolean> = {};
      diffs.forEach((d) => {
        if (d.status !== 'same') initSelect[d.factory_po_number] = true;
      });
      setSelectedPOs(initSelect);
    } catch (err: unknown) {
      showToast('err', err instanceof Error ? err.message : 'Read error');
    } finally {
      e.target.value = '';
    }
  };

  const confirmImportDiff = async () => {
    if (!diffItems) return;
    setSavingDiff(true);
    const toUpsert = diffItems
      .filter((d) => d.status !== 'same' && selectedPOs[d.factory_po_number])
      .map((d) => ({
        ...d.incoming,
        updated_at: new Date().toISOString(),
      }));

    if (toUpsert.length === 0) {
      setDiffItems(null);
      setSavingDiff(false);
      return;
    }

    const { error } = await supabase
      .from('shipping_summary')
      .upsert(toUpsert, { onConflict: 'factory_po_number' });

    if (error) {
      showToast('err', `Error: ${error.message}`);
    } else {
      showToast('ok', `Updated ${toUpsert.length} PO`);
      setDiffItems(null);
      await loadData();
    }
    setSavingDiff(false);
  };

  const handlePackingListUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const allFiles = Array.from(e.target.files || []);
    const files = allFiles.filter(
      (f) =>
        /^PP_/i.test(f.name) &&
        /\.(xlsx|xls|xlsm)$/i.test(f.name) &&
        !f.name.startsWith('~$')
    );

    if (files.length === 0) {
      showToast('err', 'Không tìm thấy file Excel nào bắt đầu bằng PP_');
      e.target.value = '';
      return;
    }

    let updated = 0;
    const notFound: string[] = [];
    const qtyMismatch: string[] = [];
    const sizeMismatch: string[] = [];

    for (const file of files) {
      const pl = await parsePackingListWithSizes(file);
      if (!pl) continue;

      const target = records.find(
        (r) => r.factory_po_number.trim().toLowerCase() === pl.factory_po_number.trim().toLowerCase()
      );
      if (!target) {
        notFound.push(`${pl.factory_po_number} (${file.name})`);
        continue;
      }

      const dbQty = Number(target.quantity_prs ?? 0);
      const plQty = Number(pl.total_qty ?? 0);
      if (pl.total_qty === null || dbQty !== plQty) {
        qtyMismatch.push(`${pl.factory_po_number} (SS: ${dbQty} ≠ PL: ${pl.total_qty ?? '?'})`);
        continue;
      }

      const plSizeKeys = Object.keys(pl.sizes);
      if (plSizeKeys.length > 0) {
        const dbSizes = target.sizes || {};
        const allSizeKeys = new Set<string>([
          ...Object.keys(dbSizes),
          ...plSizeKeys,
        ]);

        const diffSizes: string[] = [];
        for (const sz of allSizeKeys) {
          const vDb = Number(dbSizes[sz] ?? 0);
          const vPl = Number(pl.sizes[sz] ?? 0);
          if (vDb !== vPl) {
            diffSizes.push(`${sz}: ${vDb}≠${vPl}`);
          }
        }

        if (diffSizes.length > 0) {
          sizeMismatch.push(`${pl.factory_po_number} [${diffSizes.join(', ')}]`);
          continue;
        }
      }

      const { error } = await supabase
        .from('shipping_summary')
        .update({
          ctns: pl.ctns,
          nw_kgs: pl.nw_kgs,
          gw_kgs: pl.gw_kgs,
          cbm: pl.cbm,
          updated_at: new Date().toISOString(),
        })
        .eq('factory_po_number', target.factory_po_number);

      if (!error) updated++;
    }

    const warnings: string[] = [];
    if (notFound.length > 0) warnings.push(`Không thấy PO: ${notFound.join(', ')}`);
    if (qtyMismatch.length > 0) warnings.push(`Lệch tổng SL: ${qtyMismatch.join('; ')}`);
    if (sizeMismatch.length > 0) warnings.push(`Lệch size: ${sizeMismatch.join('; ')}`);

    if (warnings.length > 0) {
      showToast('err', `Đã cập nhật ${updated}/${files.length} file PP_. Bỏ qua -> ${warnings.join(' | ')}`);
    } else {
      showToast('ok', `Đã cập nhật ${updated}/${files.length} file PP_ (khớp SL)!`);
    }

    await loadData();
    e.target.value = '';
  };

  const allVisibleSelected =
    visiblePopupVals.length > 0 && visiblePopupVals.every((v) => popupTempSelected.has(v));

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 p-4 md:p-6">
      <div className="max-w-full mx-auto space-y-3">
        {/* Header & Toolbar */}
        <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-4 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h1 className="text-xl font-bold text-slate-900">WSV Shipping Portal</h1>
            <p className="text-xs text-slate-500">
              <b>{filtered.length}/{tabRecords.length}</b> rows · Double-click a cell to edit · <b>Shift+Click</b> to select range
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {hasSelection && (
              <button
                onClick={copySelectedRange}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-amber-500 text-white text-sm font-medium hover:bg-amber-600"
              >
                <Copy className="w-4 h-4" /> Copy
              </button>
            )}

            <button
              disabled={loadingLoadPlan}
              onClick={handleLoadInvoiceFromLoadPlan}
              title="Tự động lấy số Invoice từ Load Plan khớp theo khóa Factory PO + Quantity"
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-sky-600 text-white text-sm font-medium hover:bg-sky-700 disabled:opacity-50"
            >
              <FileSpreadsheet className="w-4 h-4" />
              {loadingLoadPlan ? 'Loading...' : 'Load Invoice'}
            </button>

            <input ref={tbInputRef} type="file" accept=".xlsx,.xlsm,.xls" onChange={handleTotalBalanceUpload} className="hidden" />
            <button
              onClick={() => tbInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-blue-600 text-white text-sm font-medium hover:bg-blue-700"
            >
              <Upload className="w-4 h-4" /> Import Total Balance
            </button>

            <input
              ref={plInputRef}
              type="file"
              accept=".xlsx,.xls,.xlsm"
              multiple
              onChange={handlePackingListUpload}
              className="hidden"
            />
            <button
              onClick={() => plInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-indigo-600 text-white text-sm font-medium hover:bg-indigo-700"
            >
              <Package className="w-4 h-4" /> Import Packing List
            </button>

            <button
              onClick={() => exportShippingSummary(filtered, 'xlsx')}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-emerald-600 text-white text-sm font-medium hover:bg-emerald-700"
            >
              <Download className="w-4 h-4" /> Export Excel
            </button>

            <button
              onClick={() => exportShippingSummary(filtered, 'csv')}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg border border-slate-300 bg-white text-slate-700 text-sm font-medium hover:bg-slate-50"
            >
              CSV
            </button>

            <button onClick={loadData} className="p-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50" title="Reload">
              <RefreshCw className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* 3 Tabs + Action Bar khi tick chọn PO */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 pb-2">
          <div className="flex items-center gap-2">
            <button
              onClick={() => setActiveTab('summary')}
              className={`px-4 py-2 rounded-lg text-sm font-semibold transition ${
                activeTab === 'summary'
                  ? 'bg-blue-600 text-white shadow-sm'
                  : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-100'
              }`}
            >
              Shipping Summary ({summaryCount})
            </button>
            <button
              onClick={() => setActiveTab('shipped')}
              className={`px-4 py-2 rounded-lg text-sm font-semibold transition ${
                activeTab === 'shipped'
                  ? 'bg-emerald-600 text-white shadow-sm'
                  : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-100'
              }`}
            >
              Orders Shipped ({shippedCount})
            </button>
            <button
              onClick={() => setActiveTab('cancelled')}
              className={`px-4 py-2 rounded-lg text-sm font-semibold transition ${
                activeTab === 'cancelled'
                  ? 'bg-rose-600 text-white shadow-sm'
                  : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-100'
              }`}
            >
              Cancelled ({cancelledCount})
            </button>
          </div>

          {checkedPOs.size > 0 && (
            <div className="flex flex-wrap items-center gap-2">
              {activeTab === 'summary' ? (
                <button
                  disabled={processingPOs}
                  onClick={() => moveSelectedPOs('shipped')}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-semibold text-white bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50"
                >
                  <ArrowRightCircle className="w-4 h-4" />
                  Ship ({checkedPOs.size})
                </button>
              ) : (
                <button
                  disabled={processingPOs}
                  onClick={() => moveSelectedPOs('summary')}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-semibold text-white bg-amber-600 hover:bg-amber-700 disabled:opacity-50"
                >
                  <RotateCcw className="w-4 h-4" />
                  Restore ({checkedPOs.size})
                </button>
              )}

              {activeTab !== 'cancelled' && (
                <button
                  disabled={processingPOs}
                  onClick={() => {
                    setReasonText('');
                    setReasonModal({ action: 'cancel' });
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-semibold text-white bg-rose-600 hover:bg-rose-700 disabled:opacity-50"
                >
                  <Ban className="w-4 h-4" />
                  Cancel ({checkedPOs.size})
                </button>
              )}

              <button
                disabled={processingPOs}
                onClick={() => {
                  setReasonText('');
                  setReasonModal({ action: 'delete' });
                }}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-semibold text-white bg-slate-800 hover:bg-slate-900 disabled:opacity-50"
              >
                <Trash2 className="w-4 h-4" />
                Delete ({checkedPOs.size})
              </button>
            </div>
          )}
        </div>

        {/* Status Toast */}
        {statusMsg && (
          <div
            className={`px-3 py-2 rounded-lg text-sm inline-flex items-center gap-2 ${
              statusMsg.type === 'ok'
                ? 'bg-emerald-50 text-emerald-800 border border-emerald-200'
                : 'bg-red-50 text-red-800 border border-red-200'
            }`}
          >
            {statusMsg.type === 'ok' ? <CheckCircle2 className="w-4 h-4" /> : <AlertCircle className="w-4 h-4" />}
            <span>{statusMsg.text}</span>
            <button onClick={() => setStatusMsg(null)} className="ml-2 text-xs underline">
              ×
            </button>
          </div>
        )}

        {/* Search + Paste PO List + Clear filters + Show/Hide Group Buttons */}
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-2 flex-1 min-w-[260px]">
            <div className="relative max-w-md flex-1 min-w-[240px]">
              <Search className="w-4 h-4 absolute left-3 top-2.5 text-slate-400" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search Factory PO, Customer PO, Invoice, Country..."
                className="w-full pl-9 pr-3 py-2 rounded-lg border border-slate-300 bg-white text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
              />
            </div>

            <button
              onClick={() => {
                setPasteText(pastedPoList.join('\n'));
                setShowPasteModal(true);
              }}
              className={`inline-flex items-center gap-1.5 px-3 py-2 rounded-lg border text-sm font-medium transition ${
                pastedPoList.length > 0
                  ? 'bg-indigo-600 text-white border-indigo-600 hover:bg-indigo-700'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <ClipboardPaste className="w-4 h-4" />
              {pastedPoList.length > 0 ? `Filtered: ${pastedPoList.length} POs` : 'Paste PO list'}
            </button>

            {(activeFilterCount > 0 || search.trim() !== '') && (
              <button
                onClick={() => {
                  setColFilters({});
                  setSearch('');
                  setPastedPoList([]);
                }}
                className="inline-flex items-center gap-1 px-3 py-2 rounded-lg border border-red-200 bg-red-50 text-red-700 text-xs font-medium hover:bg-red-100"
              >
                <X className="w-3.5 h-3.5" /> Clear filters ({activeFilterCount})
              </button>
            )}
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setHideInvoice((v) => !v)}
              className={`inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-medium border transition ${
                hideInvoice
                  ? 'bg-slate-800 text-white border-slate-800 hover:bg-slate-700'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              {hideInvoice ? <Eye className="w-4 h-4" /> : <EyeOff className="w-4 h-4" />}
              {hideInvoice ? 'Show Invoice' : 'Hide Invoice'}
            </button>

            <button
              type="button"
              onClick={() => setHideSizes((v) => !v)}
              className={`inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-medium border transition ${
                hideSizes
                  ? 'bg-slate-800 text-white border-slate-800 hover:bg-slate-700'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              {hideSizes ? <Eye className="w-4 h-4" /> : <EyeOff className="w-4 h-4" />}
              {hideSizes ? 'Show Sizes' : 'Hide Sizes'}
            </button>
          </div>
        </div>

        {/* Data Grid */}
        <div className="bg-white rounded-xl shadow-sm border border-slate-300 overflow-auto max-h-[72vh] select-none">
          <table ref={tableRef} className="w-max min-w-full text-xs border-separate border-spacing-0 table-fixed">
            <thead className="bg-slate-100 text-slate-700 sticky top-0 z-20">
              <tr>
                <th
                  style={{ width: CHECK_COL_WIDTH, minWidth: CHECK_COL_WIDTH, left: 0 }}
                  className="p-1 border-b border-r border-slate-300 bg-slate-200 text-center align-middle sticky top-0 z-30"
                >
                  {checkedPOs.size > 0 ? (
                    <button
                      type="button"
                      onClick={() => {
                        setCheckedPOs(new Set());
                        lastCheckedIdxRef.current = null;
                      }}
                      title={`Bỏ chọn ${checkedPOs.size} dòng`}
                      className="w-full py-0.5 rounded bg-rose-100 text-rose-700 hover:bg-rose-200 text-[10px] font-bold leading-tight transition"
                    >
                      Clear
                    </button>
                  ) : pastedPoList.length > 0 ? (
                    <input
                      type="checkbox"
                      className="w-4 h-4 accent-blue-600 cursor-pointer"
                      checked={allFilteredChecked}
                      onChange={toggleCheckAll}
                      title="Tick All"
                    />
                  ) : (
                    <span className="text-[10px] font-bold text-slate-500">✓</span>
                  )}
                </th>

                {visibleColIndices.map((origIdx, visualIdx) => {
                  const h = ALL_HEADERS[origIdx];
                  const isSize = origIdx >= SZ_START && origIdx < SZ_END;
                  const isFrozen = origIdx <= FREEZE_END_COL;
                  const w = getColWidthPx(origIdx);
                  const isFiltered = colFilters[origIdx] !== undefined;

                  const thStyle: React.CSSProperties = isFrozen
                    ? { left: stickyLeftMap[origIdx], width: w, minWidth: w, maxWidth: w }
                    : { width: w, minWidth: w, maxWidth: w };

                  return (
                    <th
                      key={h}
                      style={thStyle}
                      onMouseDown={(e) => handleCellMouseDown(-1, visualIdx, e)}
                      onMouseEnter={() => handleCellMouseEnter(-1, visualIdx)}
                      className={`p-1.5 border-b border-r border-slate-300 align-middle cursor-cell ${
                        isSize ? 'bg-slate-200/80' : 'bg-slate-100'
                      } ${
                        isFrozen
                          ? `sticky top-0 z-30 ${
                              origIdx === FREEZE_END_COL ? 'shadow-[2px_0_4px_-2px_rgba(0,0,0,0.18)]' : ''
                            }`
                          : ''
                      }`}
                    >
                      <div className="flex items-center justify-between gap-0.5">
                        <span className="flex-1 text-center whitespace-normal break-words leading-tight" title={h}>
                          {h}
                        </span>
                        <button
                          type="button"
                          onClick={(e) => openColumnFilter(origIdx, e)}
                          title={isFiltered ? `Filtered: ${h}` : `Filter ${h}`}
                          className={`shrink-0 rounded p-0.5 text-[10px] leading-none transition ${
                            isFiltered
                              ? 'bg-blue-600 text-white hover:bg-blue-700'
                              : 'text-slate-500 hover:bg-slate-300/70 hover:text-slate-800'
                          }`}
                        >
                          ▾
                        </button>
                      </div>
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody>
              {loading ? (
                <tr>
                  <td colSpan={visibleColIndices.length + 1} className="p-8 text-center text-slate-400 border-b border-slate-200">
                    Loading...
                  </td>
                </tr>
              ) : filtered.length === 0 ? (
                <tr>
                  <td colSpan={visibleColIndices.length + 1} className="p-8 text-center text-slate-400 border-b border-slate-200">
                    No data
                  </td>
                </tr>
              ) : (
                filtered.map((r, rIdx) => (
                  <ShippingRow
                    key={r.factory_po_number}
                    r={r}
                    rIdx={rIdx}
                    isChecked={checkedPOs.has(r.factory_po_number)}
                    editingColIdx={editingCell?.fpo === r.factory_po_number ? editingCell.colIdx : null}
                    visibleColIndices={visibleColIndices}
                    stickyLeftMap={stickyLeftMap}
                    onToggle={toggleCheckOne}
                    onOpenPoModal={(row) => { setSelectedPoModal(row); setPoModalZoom(100); }}
                                        activeColIdx={activeCellPos?.cIdx ?? null}
                    onStartEdit={handleStartEdit}
                    onCancelEdit={handleCancelEdit}
                    onRequestEdit={requestFieldEdit}
                    onCellMouseDown={handleCellMouseDown}
                    onCellMouseEnter={handleCellMouseEnter}
                  />
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Modal Xác nhận sửa thông tin */}
      {editConfirm && (
        <div className="fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-xl shadow-xl max-w-md w-full p-5 space-y-4">
            <h2 className="font-bold text-base text-slate-900">Confirm Edit</h2>
            <p className="text-sm text-slate-700">
              PO: <b>{editConfirm.fpo}</b><br />
              Field: <b>{editConfirm.label}</b>
            </p>
            <div className="p-3 rounded-lg bg-slate-50 border border-slate-200 text-sm break-words">
              <span className="line-through text-slate-400">{editConfirm.oldVal}</span>
              <span className="mx-2 text-slate-500">→</span>
              <span className="font-semibold text-blue-700">{editConfirm.newValRaw}</span>
            </div>
            <div className="flex justify-end gap-2">
              <button
                onClick={() => setEditConfirm(null)}
                className="px-4 py-1.5 rounded-lg border border-slate-300 text-sm hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                onClick={applyConfirmedEdit}
                className="px-4 py-1.5 rounded-lg bg-blue-600 text-white text-sm font-medium hover:bg-blue-700"
              >
                Save
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Cancel / Delete bắt buộc ghi Reason */}
      {reasonModal && (
        <div className="fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-xl shadow-xl max-w-md w-full p-5 space-y-4">
            <h2 className="font-bold text-base text-slate-900">
              {reasonModal.action === 'cancel'
                ? `Cancel ${checkedPOs.size} PO`
                : `Delete ${checkedPOs.size} PO`}
            </h2>
            <div className="space-y-1.5">
              <label className="text-xs font-medium text-slate-600">
                Reason (required):
              </label>
              <textarea
                rows={3}
                autoFocus
                value={reasonText}
                onChange={(e) => setReasonText(e.target.value)}
                placeholder="e.g. customer cancel orders"
                className="w-full p-2.5 border border-slate-300 rounded-lg text-sm focus:outline-none focus:ring-2 focus:ring-rose-500"
              />
            </div>
            <div className="flex justify-end gap-2">
              <button
                onClick={() => setReasonModal(null)}
                className="px-4 py-1.5 rounded-lg border border-slate-300 text-sm hover:bg-slate-50"
              >
                Close
              </button>
              <button
                disabled={!reasonText.trim() || processingPOs}
                onClick={confirmReasonAction}
                className={`px-4 py-1.5 rounded-lg text-white text-sm font-medium disabled:opacity-50 ${
                  reasonModal.action === 'cancel'
                    ? 'bg-rose-600 hover:bg-rose-700'
                    : 'bg-slate-900 hover:bg-black'
                }`}
              >
                Confirm {reasonModal.action === 'cancel' ? 'Cancel' : 'Delete'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Dán list PO */}
      {showPasteModal && (
        <div className="fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-xl shadow-xl max-w-md w-full flex flex-col">
            <div className="p-4 border-b border-slate-200 flex items-center justify-between">
              <h2 className="font-bold text-base">Paste PO list</h2>
              <button onClick={() => setShowPasteModal(false)} className="text-slate-400 hover:text-slate-700">✕</button>
            </div>
            <div className="p-4 space-y-2">
              <textarea
                rows={8}
                autoFocus
                value={pasteText}
                onChange={(e) => setPasteText(e.target.value)}
                placeholder={'PO-001\nPO-002\nPO-003'}
                className="w-full p-2.5 border border-slate-300 rounded-lg text-sm font-mono focus:outline-none focus:ring-2 focus:ring-indigo-500"
              />
            </div>
            <div className="p-4 border-t border-slate-200 flex items-center justify-between">
              <button
                onClick={() => {
                  setPasteText('');
                  setPastedPoList([]);
                  setShowPasteModal(false);
                }}
                className="px-3 py-1.5 text-sm text-red-600 hover:bg-red-50 rounded-lg"
              >
                Clear
              </button>
              <div className="flex gap-2">
                <button
                  onClick={() => setShowPasteModal(false)}
                  className="px-4 py-1.5 rounded-lg border border-slate-300 text-sm hover:bg-slate-50"
                >
                  Close
                </button>
                <button
                  onClick={applyPastedList}
                  className="px-4 py-1.5 rounded-lg bg-indigo-600 text-white text-sm font-medium hover:bg-indigo-700"
                >
                  Apply
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Popup Bộ lọc kiểu Excel */}
      {filterPopup && (
        <>
          <div className="fixed inset-0 z-40" onClick={() => setFilterPopup(null)} />
          <div
            style={{ top: filterPopup.top, left: filterPopup.left }}
            className="fixed z-50 w-[250px] bg-white rounded-lg shadow-xl border border-slate-300 text-xs flex flex-col max-h-[340px]"
          >
            <div className="p-2 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-2 rounded-t-lg">
              <div className="flex items-center gap-1 font-semibold text-slate-700 truncate">
                <Filter className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                <span className="truncate">{ALL_HEADERS[filterPopup.colIdx]}</span>
              </div>
              <button onClick={() => setFilterPopup(null)} className="text-slate-400 hover:text-slate-700">
                ✕
              </button>
            </div>

            <div className="p-2 border-b border-slate-200">
              <input
                type="text"
                autoFocus
                value={popupSearch}
                onChange={(e) => {
                  const text = e.target.value;
                  setPopupSearch(text);
                  const raw = text.trim().toLowerCase();
                  if (!raw) {
                    setPopupTempSelected(new Set(popupUniqueValues));
                  } else {
                    const tokens = raw
                      .split(/[\r\n\t,]+/)
                      .map((t) => t.trim())
                      .filter(Boolean);
                    const matched = popupUniqueValues.filter((v) => {
                      const label = v === BLANK_KEY ? '(trống)' : v.toLowerCase();
                      return tokens.some((tok) => label.includes(tok));
                    });
                    setPopupTempSelected(new Set(matched));
                  }
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    applyPopupFilter();
                  }
                }}
                placeholder="Search or paste (Enter)..."
                className="w-full px-2 py-1 border border-slate-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500"
              />
            </div>

            <div className="p-2 overflow-y-auto flex-1 space-y-1">
              <label className="flex items-center gap-2 px-1 py-0.5 rounded hover:bg-slate-100 cursor-pointer font-medium">
                <input
                  type="checkbox"
                  checked={allVisibleSelected}
                  onChange={(e) => {
                    const next = new Set(popupTempSelected);
                    if (e.target.checked) {
                      visiblePopupVals.forEach((v) => next.add(v));
                    } else {
                      visiblePopupVals.forEach((v) => next.delete(v));
                    }
                    setPopupTempSelected(next);
                  }}
                />
                <span>(Select all)</span>
              </label>

              {visiblePopupVals.map((v) => (
                <label
                  key={v}
                  className="flex items-center gap-2 px-1 py-0.5 rounded hover:bg-slate-100 cursor-pointer"
                >
                  <input
                    type="checkbox"
                    checked={popupTempSelected.has(v)}
                    onChange={(e) => {
                      const next = new Set(popupTempSelected);
                      if (e.target.checked) next.add(v);
                      else next.delete(v);
                      setPopupTempSelected(next);
                    }}
                  />
                  <span className={`truncate ${v === BLANK_KEY ? 'italic text-slate-400' : ''}`}>
                    {v === BLANK_KEY ? '(Blank)' : v}
                  </span>
                </label>
              ))}
              {visiblePopupVals.length === 0 && (
                <div className="text-center text-slate-400 py-3">No matches</div>
              )}
            </div>

            <div className="p-2 border-t border-slate-200 bg-slate-50 flex items-center justify-between gap-1 rounded-b-lg">
              <button
                onClick={() => clearColumnFilter(filterPopup.colIdx)}
                className="px-2 py-1 text-red-600 hover:bg-red-50 rounded"
              >
                Clear
              </button>
              <div className="flex gap-1">
                <button
                  onClick={() => setFilterPopup(null)}
                  className="px-2 py-1 border border-slate-300 bg-white rounded hover:bg-slate-100"
                >
                  Close
                </button>
                <button
                  onClick={applyPopupFilter}
                  className="px-2.5 py-1 bg-blue-600 text-white rounded font-medium hover:bg-blue-700"
                >
                  Apply
                </button>
              </div>
            </div>
          </div>
        </>
      )}

      {/* Modal Diff & Preview */}
      {diffItems && (
        <div className="fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
          <div className="bg-white rounded-xl shadow-xl max-w-4xl w-full max-h-[85vh] flex flex-col">
            <div className="p-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h2 className="font-bold text-lg">Total Balance Diff</h2>
                <p className="text-xs text-slate-500">
                  New: <b>{diffItems.filter((d) => d.status === 'new').length}</b> | Changed:{' '}
                  <b>{diffItems.filter((d) => d.status === 'changed').length}</b> | Same:{' '}
                  <b>{diffItems.filter((d) => d.status === 'same').length}</b>
                </p>
              </div>
              <button onClick={() => setDiffItems(null)} className="text-slate-500 hover:text-slate-800">
                ✕
              </button>
            </div>

            <div className="p-4 overflow-y-auto space-y-2 flex-1">
              {diffItems.map((item) => (
                <div
                  key={item.factory_po_number}
                  className={`p-3 rounded-lg border text-sm ${
                    item.status === 'new'
                      ? 'bg-emerald-50 border-emerald-200'
                      : item.status === 'changed'
                      ? 'bg-amber-50 border-amber-200'
                      : 'bg-slate-50 border-slate-200 opacity-75'
                  }`}
                >
                  <div className="flex items-center gap-2">
                    {item.status !== 'same' && (
                      <input
                        type="checkbox"
                        checked={!!selectedPOs[item.factory_po_number]}
                        onChange={(e) =>
                          setSelectedPOs((prev) => ({
                            ...prev,
                            [item.factory_po_number]: e.target.checked,
                          }))
                        }
                      />
                    )}
                    <span className="font-bold">{item.factory_po_number}</span>
                    <span
                      className={`px-2 py-0.5 rounded text-xs font-semibold ${
                        item.status === 'new'
                          ? 'bg-emerald-600 text-white'
                          : item.status === 'changed'
                          ? 'bg-amber-500 text-white'
                          : 'bg-slate-400 text-white'
                      }`}
                    >
                      {item.status.toUpperCase()}
                    </span>
                  </div>
                  {item.changes.length > 0 && (
                    <ul className="mt-2 ml-6 space-y-0.5 text-xs text-slate-700 list-disc">
                      {item.changes.map((c, i) => (
                        <li key={i}>
                          <b>{c.label}:</b> <span className="line-through text-slate-400">{c.oldVal}</span> →{' '}
                          <span className="font-semibold text-amber-800">{c.newVal}</span>
                        </li>
                      ))}
                    </ul>
                  )}
                </div>
              ))}
            </div>

            <div className="p-4 border-t border-slate-200 flex justify-end gap-2">
              <button onClick={() => setDiffItems(null)} className="px-4 py-2 rounded-lg border border-slate-300 text-sm hover:bg-slate-50">
                Close
              </button>
              <button
                disabled={savingDiff}
                onClick={confirmImportDiff}
                className="px-4 py-2 rounded-lg bg-blue-600 text-white text-sm font-medium hover:bg-blue-700 disabled:opacity-50"
              >
                {savingDiff ? 'Saving...' : 'Confirm'}
              </button>
            </div>
          </div>
        </div>
      )}
      {selectedPoModal && (
        <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl shadow-2xl border border-slate-200 w-full max-w-5xl max-h-[90vh] flex flex-col overflow-hidden">
            <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-3 border-b border-slate-200 bg-slate-50">
              <div className="flex items-center gap-2">
                <h3 className="text-base font-bold text-slate-900">
                  Chi tiết Factory PO: {selectedPoModal.factory_po_number}
                </h3>
                <span className="text-[11px] px-2 py-0.5 rounded bg-slate-200 text-slate-700 font-medium">
                  Factory PO đã khóa
                </span>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setPoModalZoom((z) => Math.max(50, z - 25))}
                  className="px-2 py-1 text-xs font-semibold rounded border border-slate-300 bg-white hover:bg-slate-100"
                >
                  -
                </button>
                <input
                  type="range"
                  min={50}
                  max={500}
                  step={25}
                  value={poModalZoom}
                  onChange={(e) => setPoModalZoom(Number(e.target.value))}
                  className="w-28 accent-blue-600"
                />
                <button
                  type="button"
                  onClick={() => setPoModalZoom((z) => Math.min(500, z + 25))}
                  className="px-2 py-1 text-xs font-semibold rounded border border-slate-300 bg-white hover:bg-slate-100"
                >
                  +
                </button>
                <button
                  type="button"
                  onClick={() => setPoModalZoom(100)}
                  className="px-2 py-1 text-xs font-semibold rounded border border-slate-300 bg-white hover:bg-slate-100 min-w-[52px]"
                >
                  {poModalZoom}%
                </button>
                <button
                  type="button"
                  onClick={() => setSelectedPoModal(null)}
                  className="px-2.5 py-1 text-xs font-semibold rounded bg-slate-200 text-slate-800 hover:bg-slate-300"
                >
                  Đóng
                </button>
              </div>
            </div>

            <div className="flex-1 overflow-auto p-4 bg-slate-100">
              <div
                style={{
                  transform: `scale(${poModalZoom / 100})`,
                  transformOrigin: 'top left',
                  width: poModalZoom > 100 ? `${100 / (poModalZoom / 100)}%` : '100%',
                }}
              >
                <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-3 bg-white p-4 rounded-lg border border-slate-200">
                  {Object.entries(selectedPoModal).map(([key, val]) => {
                    if (key === 'id') return null;
                    const isLocked = key === 'factory_po_number';
                    return (
                      <label key={key} className="flex flex-col gap-1 text-xs">
                        <span className="font-semibold text-slate-600 uppercase tracking-wide text-[10px]">
                          {key.replace(/_/g, ' ')}
                        </span>
                        <input
                          type="text"
                          disabled={isLocked}
                          value={val === null || val === undefined ? '' : String(val)}
                          onChange={(e) =>
                            setSelectedPoModal((prev) =>
                              prev ? ({ ...prev, [key]: e.target.value } as ShippingRecord) : prev
                            )
                          }
                          className={`px-2 py-1.5 rounded border text-xs ${
                            isLocked
                              ? 'bg-slate-100 border-slate-200 text-slate-500 cursor-not-allowed'
                              : 'bg-white border-slate-300 text-slate-900 focus:outline-none focus:ring-1 focus:ring-blue-500'
                          }`}
                        />
                      </label>
                    );
                  })}
                </div>
              </div>
            </div>

            <div className="flex items-center justify-end gap-2 px-4 py-3 border-t border-slate-200 bg-white">
              <button
                type="button"
                onClick={() => setSelectedPoModal(null)}
                className="px-3 py-1.5 text-xs font-semibold rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-50"
              >
                Hủy
              </button>
              <button
                type="button"
                disabled={poModalSaving}
                onClick={handleSavePoModal}
                className="px-4 py-1.5 text-xs font-semibold rounded-lg bg-blue-600 text-white hover:bg-blue-700 disabled:opacity-60"
              >
                {poModalSaving ? 'Đang lưu...' : 'Lưu thay đổi'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}