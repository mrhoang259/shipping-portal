'use client';
import { useLanguage } from '@/components/LanguageProvider';
import { useAuth } from '@/components/AuthProvider';

import { loadInvoicesFromLoadPlanStorage } from '@/lib/shippingSummarySync';
import OrderDetailsDiffModal from '@/components/OrderDetailsDiffModal';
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
  parseTotalBalanceWithSheets,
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

ALL_HEADERS.push('Order receive date');
const ORDER_RECEIVE_DATE_COL_IDX = ALL_HEADERS.length - 1;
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
  3: 140,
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
  [ORDER_RECEIVE_DATE_COL_IDX]: 120,
};

function getColWidthPx(origIdx: number): number {
  if (origIdx >= SZ_START && origIdx < SZ_END) return 48;
  return COL_WIDTH_PX[origIdx] ?? 105;
}

const EDITABLE_FIELD_MAP: Record<number, { field: keyof ShippingRecord; type: 'text' | 'number' | 'date'; label: string }> = {
  1: { field: 'invoice_no', type: 'text', label: 'Invoice number' },
  2: { field: 'invoice_date', type: 'date', label: 'Invoice date' },
  3: { field: 'po_number', type: 'text', label: 'Customer PO Number' },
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
  [ORDER_RECEIVE_DATE_COL_IDX]: { field: 'order_receive_date', type: 'date', label: 'Order receive date' },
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
    1: r.invoice_no ?? '',
    2: formatDateDisplay(getEffectiveInvoiceDate(r)),
    3: r.po_number ?? '',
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
    [ORDER_RECEIVE_DATE_COL_IDX]: formatDateDisplay(r.order_receive_date),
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
  const { hasPermission } = useAuth();
  const [records, setRecords] = useState<ShippingRecord[]>([]);
  const [selectedPoModal, setSelectedPoModal] = useState<ShippingRecord | null>(null);
  const [poModalZoom, setPoModalZoom] = useState<number>(100);
  const [poModalSaving, setPoModalSaving] = useState<boolean>(false);
  const [activeCellPos, setActiveCellPos] = useState<{ rIdx: number; cIdx: number } | null>(null);
  const [loading, setLoading] = useState(true);
  const [loadingLoadPlan, setLoadingLoadPlan] = useState(false);
  const { locale } = useLanguage();
  const isVi = locale === 'vi';
  const [activeTab, setActiveTab] = useState<'summary' | 'shipped' | 'cancelled'>('summary');
  const [search, setSearch] = useState('');
  const [hideInvoice, setHideInvoice] = useState(false);
  const [hideSizes, setHideSizes] = useState(true);
  const [statusMsg, setStatusMsg] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  const [showPasteModal, setShowPasteModal] = useState(false);
  const [pasteText, setPasteText] = useState('');
  const [pastedPoList, setPastedPoList] = useState<string[]>([]);

  const [checkedPOs, setCheckedPOs] = useState<Set<string>>(new Set());
  const [processingPOs, setProcessingPOs] = useState(false);
  const lastCheckedIdxRef = useRef<number | null>(null);

  const [editingCell, setEditingCell] = useState<{ fpo: string; colIdx: number } | null>(null);

  const [bulkEditOpen, setBulkEditOpen] = useState(false);
  const [bulkEditField, setBulkEditField] = useState('ship_window_end_date');
  const [bulkEditValue, setBulkEditValue] = useState('');
  const [bulkEditSearch, setBulkEditSearch] = useState('');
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
  const [plPreviewOpen, setPlPreviewOpen] = useState(false);
  const [plPreviewRows, setPlPreviewRows] = useState<Array<{
    factory_po_number: string;
    recordId: string | number | null;
    ssQty: number;
    plQty: number;
    ctns: number | null;
    nw: number | null;
    gw: number | null;
    cbm: number | null;
    status: 'match' | 'qty_mismatch' | 'size_mismatch' | 'missing_pl';
    note: string;
    fileName?: string | null;
  }>>([]);
  const [plSyncing, setPlSyncing] = useState(false);
  const [shippedModalOpen, setShippedModalOpen] = useState(false);
  const [shippedLoading, setShippedLoading] = useState(false);
  const [shippedSyncing, setShippedSyncing] = useState(false);
  const [shippedComment, setShippedComment] = useState('');
  const [shippedSelected, setShippedSelected] = useState<Set<string>>(new Set());
  const [shippedPreviewRows, setShippedPreviewRows] = useState<Array<{
    factory_po_number: string;
    invoice_no: string;
    ssQty: number;
    lpQty: number;
    lpStatus: string;
    actualShipDate: string;
    sourceSheet: string;
    status: 'match' | 'qty_mismatch';
  }>>([]);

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
    if (!selectedPoModal || !hasPermission('orders_summary', 'edit')) return;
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
    setHasSelection((prev) => (prev ? false : prev));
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

function matchesSearchQuery(rawInput: string, candidates: string[]): boolean {
  const norm = (s: string) =>
    s.replace(/\s*\|\s*/g, ' | ').replace(/\s+/g, ' ').trim().toLowerCase();
  const q = norm(rawInput);
  if (!q) return true;

  const cleanedCandidates = candidates.map((c) => norm(c)).filter(Boolean);
  if (cleanedCandidates.length === 0) return false;

  if (q.includes('|')) {
    const phrases = q
      .split(/[,;]+/)
      .map((p) => norm(p))
      .filter(Boolean);
    return phrases.some((phrase) => cleanedCandidates.some((v) => v.includes(phrase)));
  }

  if (cleanedCandidates.some((v) => v.includes(q))) return true;

  const tokens = q.split(/[\s,;]+/).map((t) => t.trim()).filter(Boolean);
  if (tokens.length === 0) return true;
  return tokens.some((tok) => cleanedCandidates.some((v) => v.includes(tok)));
}



  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    const activeEntries = Object.entries(colFilters);

    return tabRecords.filter((r) => {
      if (pastedPoList.length > 0) {
        const fpo = r.factory_po_number.toLowerCase();
        const cpo = (r.po_number || '').toLowerCase();
        const matchList = pastedPoList.some(
          (tok) => fpo === tok || cpo === tok || fpo.includes(tok) || cpo.includes(tok)
        );
        if (!matchList) return false;
      }

      if (q) {
        const rowValues = Object.values(r).flatMap((val) => {
          if (val === null || val === undefined) return [];
          if (typeof val === 'object') {
            return Object.values(val as Record<string, unknown>).map((sub) => String(sub ?? ''));
          }
          return [String(val)];
        });
        if (!matchesSearchQuery(search, rowValues)) return false;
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

  // Tu dong nhay sang tab co ket qua neu tab hien tai khong tim thay
  useEffect(() => {
    const hasSearch = search.trim() !== '';
    const hasPoList = pastedPoList.length > 0;
    if (!hasSearch && !hasPoList) return;
    if (filtered.length > 0) return;

    const getTabForRecord = (r: any): 'summary' | 'shipped' | 'cancelled' => {
      if (r.old_swed === 'Shipped') return 'shipped';
      if (r.old_swed === 'Cancelled') return 'cancelled';
      return 'summary';
    };

    const otherTabs = (['summary', 'shipped', 'cancelled'] as const).filter((t) => t !== activeTab);
    for (const targetTab of otherTabs) {
      const found = records.some((r: any) => {
        if (getTabForRecord(r) !== targetTab) return false;
        const rowValues = Object.values(r).map((v) => String(v ?? ''));
        if (hasPoList) {
          const okPo = pastedPoList.some((po) => {
            const poLow = po.trim().toLowerCase();
            return poLow && rowValues.some((v) => v.toLowerCase().includes(poLow));
          });
          if (!okPo) return false;
        }
        if (hasSearch && !matchesSearchQuery(search, rowValues)) return false;
        return true;
      });
      if (found) {
        setActiveTab(targetTab);
        break;
      }
    }
  }, [search, pastedPoList, filtered.length, activeTab, records]);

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
    if (!hasPermission('orders_summary', 'edit')) return;
    setEditingCell({ fpo, colIdx });
  }, [hasPermission]);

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

  const handleBulkEdit = async () => {
    if (checkedPOs.size === 0) return;
    setProcessingPOs(true);
    try {
      const fpos = Array.from(checkedPOs);
      const payload: Record<string, any> = { [bulkEditField]: bulkEditValue.trim() || null };
      const { error } = await supabase
        .from('shipping_summary')
        .update(payload)
        .in('factory_po_number', fpos);
      if (error) throw error;
      setRecords((prev: any[]) =>
        prev.map((r) =>
          checkedPOs.has(String(r.factory_po_number ?? ''))
            ? { ...r, [bulkEditField]: payload[bulkEditField] }
            : r
        )
      );
      setStatusMsg({ type: 'ok', text: 'Đã cập nhật ' + bulkEditField + ' cho ' + fpos.length + ' dòng!' });
      setBulkEditOpen(false);
      setBulkEditValue('');
    } catch (err: any) {
      setStatusMsg({ type: 'err', text: 'Lỗi Bulk Edit: ' + (err?.message || String(err)) });
    } finally {
      setProcessingPOs(false);
    }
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
      if (!hasPermission('orders_summary', 'edit')) return;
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
        const oldInv = String(records[i].invoice_no ?? '').trim();
        const newInv = String(result.updatedRows[i]?.invoice_no ?? '').trim();
        if (newInv && newInv !== oldInv) {
          updates.push(
            supabase
              .from('shipping_summary')
              .update({
                invoice_no: newInv,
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

        if (table.tHead?.rows[0]) {
      const tr0 = table.tHead.rows[0];
      for (let i = 0; i < tr0.cells.length; i++) {
        tr0.cells[i].classList.remove("bg-blue-100", "ring-1", "ring-inset", "ring-blue-400");
      }
    }
    if (table.tHead?.rows[1]) {
      const tr1 = table.tHead.rows[1];
      for (let i = 0; i < tr1.cells.length; i++) {
        tr1.cells[i].classList.remove("bg-blue-100", "ring-1", "ring-inset", "ring-blue-400");
      }
    }
    if (rMin <= -2 && rMax >= -2 && table.tHead?.rows[0]) {
      const totalRow = table.tHead.rows[0];
      for (let c = cMin; c <= cMax; c++) {
        const cell = totalRow.cells[c + 1];
        if (cell) cell.classList.add("bg-blue-100", "ring-1", "ring-inset", "ring-blue-400");
      }
    }
    if (rMin <= -1 && rMax >= -1 && table.tHead?.rows[1]) {
      const headerRow = table.tHead.rows[1] ?? table.tHead.rows[0];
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

    if (rMin <= -2 && rMax >= -2 && tableRef.current?.tHead?.rows[0]) {
      const tRow = tableRef.current.tHead.rows[0];
      const tCols: string[] = [];
      for (let c = cMin; c <= cMax; c++) {
        tCols.push((tRow.cells[c + 1]?.textContent ?? '').trim());
      }
      lines.push(tCols.join('\t'));
    }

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
        if (window.getSelection()?.toString()) return;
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
      const { records: parsed, sheetInfo } = await parseTotalBalanceWithSheets(file);
      const diffs = diffTotalBalance(parsed, records, sheetInfo);
      setDiffItems(diffs);
      const initSelect: Record<string, boolean> = {};
      diffs.forEach((d) => {
        if (d.status === 'same') return;
        if (d.status === 'moved_shipped' && d.alreadyInShipped) {
          initSelect[d.factory_po_number] = false;
        } else {
          initSelect[d.factory_po_number] = true;
        }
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
    const selected = diffItems.filter((d) => d.status !== 'same' && selectedPOs[d.factory_po_number]);

    const nowIso = new Date().toISOString();

    const toInsert = selected
      .filter((d) => d.status === 'new')
      .map((d) => {
        const clean = { ...(d.incoming as Record<string, unknown>) };
        if (clean.id === null || clean.id === undefined || clean.id === '') {
          delete clean.id;
        }
        return { ...clean, updated_at: nowIso };
      });

    const toUpdate = selected
      .filter((d) => d.status === 'changed')
      .map((d) => {
        const clean = { ...(d.incoming as Record<string, unknown>) };
        delete clean.id;
        return {
          fpo: d.factory_po_number,
          payload: { ...clean, updated_at: nowIso },
        };
      });

    const toMarkShipped = selected
      .filter((d) => d.status === 'moved_shipped' && !d.alreadyInShipped)
      .map((d) => d.factory_po_number);

    const toMarkCancelled = selected
      .filter((d) => d.status === 'moved_cancelled')
      .map((d) => d.factory_po_number);

    const toDelete = selected
      .filter((d) => d.status === 'removed' || (d.status === 'moved_shipped' && d.alreadyInShipped))
      .map((d) => d.factory_po_number);

    if (
      toInsert.length === 0 &&
      toUpdate.length === 0 &&
      toMarkShipped.length === 0 &&
      toMarkCancelled.length === 0 &&
      toDelete.length === 0
    ) {
      setDiffItems(null);
      setSavingDiff(false);
      return;
    }

    let errMsg: string | null = null;

    if (toInsert.length > 0) {
      const { error } = await supabase.from('shipping_summary').insert(toInsert);
      if (error) errMsg = error.message;
    }

    if (!errMsg && toUpdate.length > 0) {
      for (const item of toUpdate) {
        const { error } = await supabase
          .from('shipping_summary')
          .update(item.payload)
          .eq('factory_po_number', item.fpo);
        if (error) {
          errMsg = error.message;
          break;
        }
      }
    }

    if (!errMsg && toMarkShipped.length > 0) {
      const { error } = await supabase
        .from('shipping_summary')
        .update({ shipment_status: 'Shipped', updated_at: nowIso })
        .in('factory_po_number', toMarkShipped);
      if (error) errMsg = error.message;
    }

    if (!errMsg && toMarkCancelled.length > 0) {
      const { error } = await supabase
        .from('shipping_summary')
        .update({ shipment_status: 'Cancelled', updated_at: nowIso })
        .in('factory_po_number', toMarkCancelled);
      if (error) errMsg = error.message;
    }

    if (!errMsg && toDelete.length > 0) {
      const { error } = await supabase
        .from('shipping_summary')
        .delete()
        .in('factory_po_number', toDelete);
      if (error) errMsg = error.message;
    }

    if (errMsg) {
      showToast('err', `Error: ${errMsg}`);
    } else {
      const parts: string[] = [];
      if (toInsert.length > 0) parts.push(`Inserted ${toInsert.length}`);
      if (toUpdate.length > 0) parts.push(`Updated ${toUpdate.length}`);
      if (toDelete.length > 0) parts.push(`Removed ${toDelete.length}`);
      showToast('ok', `${parts.join(', ')} PO`);
      setDiffItems(null);
      await loadData();
    }
    setSavingDiff(false);
  };

  const handleSyncFromPackingLists = async () => {
    try {
      const { data: plRows, error: plErr } = await supabase
        .from('packing_lists')
        .select('factory_po_number, qty, ctns, nw, gw, cbm, size_breakdown, file_name, status')
        .eq('status', 'active');

      if (plErr) throw plErr;
      if (!plRows || plRows.length === 0) {
        showToast('err', 'Chưa có Packing List nào đang theo dõi trên hệ thống.');
        return;
      }

      const plMap = new Map<string, (typeof plRows)[number]>();
      for (const pl of plRows) {
        const key = (pl.factory_po_number || '').trim().toLowerCase();
        if (key) plMap.set(key, pl);
      }

      const tickedKeys = Array.from(checkedPOs).map((k) => String(k).trim().toLowerCase());
      const useFilteredSelection = tickedKeys.length > 0 && tickedKeys.length < records.length;

      const preview: Array<{
        factory_po_number: string;
        recordId: string | number | null;
        ssQty: number;
        plQty: number;
        ctns: number | null;
        nw: number | null;
        gw: number | null;
        cbm: number | null;
        status: 'match' | 'qty_mismatch' | 'size_mismatch' | 'missing_pl';
        note: string;
        fileName?: string | null;
      }> = [];

      if (useFilteredSelection) {
        for (const key of tickedKeys) {
          const target = records.find((r) => r.factory_po_number.trim().toLowerCase() === key);
          if (!target) continue;
          const pl = plMap.get(key);
          if (!pl) {
            preview.push({
              factory_po_number: target.factory_po_number,
              recordId: target.id ?? null,
              ssQty: Number(target.quantity_prs ?? 0),
              plQty: 0,
              ctns: null,
              nw: null,
              gw: null,
              cbm: null,
              status: 'missing_pl',
              note: 'Chưa có Packing List',
            });
            continue;
          }
          const ssQty = Number(target.quantity_prs ?? 0);
          const plQty = Number(pl.qty ?? 0);
          if (ssQty !== plQty) {
            preview.push({
              factory_po_number: target.factory_po_number,
              recordId: target.id ?? null,
              ssQty,
              plQty,
              ctns: pl.ctns ?? null,
              nw: pl.nw ?? null,
              gw: pl.gw ?? null,
              cbm: pl.cbm ?? null,
              status: 'qty_mismatch',
              note: `Lệch tổng SL (${ssQty} ≠ ${plQty})`,
              fileName: pl.file_name,
            });
            continue;
          }
          const plSizes = (pl.size_breakdown && typeof pl.size_breakdown === 'object' ? pl.size_breakdown : {}) as Record<string, number>;
          const dbSizes = target.sizes || {};
          const allSizeKeys = Array.from(new Set([...Object.keys(dbSizes), ...Object.keys(plSizes)]));
          const diffSizes: string[] = [];
          for (const sz of allSizeKeys) {
            const vDb = Number(dbSizes[sz] ?? 0);
            const vPl = Number(plSizes[sz] ?? 0);
            if (vDb !== vPl) diffSizes.push(`${sz}: ${vDb}≠${vPl}`);
          }
          if (diffSizes.length > 0) {
            preview.push({
              factory_po_number: target.factory_po_number,
              recordId: target.id ?? null,
              ssQty,
              plQty,
              ctns: pl.ctns ?? null,
              nw: pl.nw ?? null,
              gw: pl.gw ?? null,
              cbm: pl.cbm ?? null,
              status: 'size_mismatch',
              note: `Lệch size: ${diffSizes.slice(0, 4).join(', ')}${diffSizes.length > 4 ? '...' : ''}`,
              fileName: pl.file_name,
            });
          } else {
            preview.push({
              factory_po_number: target.factory_po_number,
              recordId: target.id ?? null,
              ssQty,
              plQty,
              ctns: pl.ctns ?? null,
              nw: pl.nw ?? null,
              gw: pl.gw ?? null,
              cbm: pl.cbm ?? null,
              status: 'match',
              note: 'Khớp',
              fileName: pl.file_name,
            });
          }
        }
      } else {
        for (const pl of plRows) {
          const fpo = (pl.factory_po_number || '').trim();
          if (!fpo) continue;
          const target = records.find((r) => r.factory_po_number.trim().toLowerCase() === fpo.toLowerCase());
          if (!target) continue;
          const ssQty = Number(target.quantity_prs ?? 0);
          const plQty = Number(pl.qty ?? 0);
          if (ssQty !== plQty) {
            preview.push({
              factory_po_number: target.factory_po_number,
              recordId: target.id ?? null,
              ssQty,
              plQty,
              ctns: pl.ctns ?? null,
              nw: pl.nw ?? null,
              gw: pl.gw ?? null,
              cbm: pl.cbm ?? null,
              status: 'qty_mismatch',
              note: `Lệch tổng SL (${ssQty} ≠ ${plQty})`,
              fileName: pl.file_name,
            });
            continue;
          }
          const plSizes = (pl.size_breakdown && typeof pl.size_breakdown === 'object' ? pl.size_breakdown : {}) as Record<string, number>;
          const dbSizes = target.sizes || {};
          const allSizeKeys = Array.from(new Set([...Object.keys(dbSizes), ...Object.keys(plSizes)]));
          const diffSizes: string[] = [];
          for (const sz of allSizeKeys) {
            const vDb = Number(dbSizes[sz] ?? 0);
            const vPl = Number(plSizes[sz] ?? 0);
            if (vDb !== vPl) diffSizes.push(`${sz}: ${vDb}≠${vPl}`);
          }
          if (diffSizes.length > 0) {
            preview.push({
              factory_po_number: target.factory_po_number,
              recordId: target.id ?? null,
              ssQty,
              plQty,
              ctns: pl.ctns ?? null,
              nw: pl.nw ?? null,
              gw: pl.gw ?? null,
              cbm: pl.cbm ?? null,
              status: 'size_mismatch',
              note: `Lệch size: ${diffSizes.slice(0, 4).join(', ')}${diffSizes.length > 4 ? '...' : ''}`,
              fileName: pl.file_name,
            });
          } else {
            preview.push({
              factory_po_number: target.factory_po_number,
              recordId: target.id ?? null,
              ssQty,
              plQty,
              ctns: pl.ctns ?? null,
              nw: pl.nw ?? null,
              gw: pl.gw ?? null,
              cbm: pl.cbm ?? null,
              status: 'match',
              note: 'Khớp',
              fileName: pl.file_name,
            });
          }
        }
      }

      if (preview.length === 0) {
        showToast('err', 'Không có PO nào khớp giữa Summary Shipping và Packing List.');
        return;
      }

      setPlPreviewRows(preview);
      setPlPreviewOpen(true);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      showToast('err', 'Lỗi tải dữ liệu Packing List: ' + msg);
    }
  };

  const handleOpenSyncShippedModal = async () => {
    setShippedLoading(true);
    try {
      const { data, error } = await supabase
        .from('load_plan_state')
        .select('rows')
        .eq('id', 'main')
        .maybeSingle();

      if (error) throw error;
      const lpRows = Array.isArray(data?.rows) ? data.rows : [];
      if (lpRows.length === 0) {
        showToast('err', 'Chưa có dữ liệu Load Plan trên hệ thống.');
        return;
      }

      // Quet ca 2 sheet (Dang theo doi va Luu tru) - khong loc bo theo archived/tab
      const lpShippedMap = new Map<string, {
        factory_po_number: string;
        qty: number;
        lpStatus: string;
        actualShipDate: string;
        sourceSheet: string;
      }>();

      for (const raw of lpRows) {
        const r = raw as Record<string, unknown>;
        const rawStatus = String(r.shipment_status ?? r.status ?? '').trim();
        if (!rawStatus.toLowerCase().includes('shipped')) continue;

        const fpo = String(r.factory_po_number ?? '').trim();
        if (!fpo) continue;
        const key = fpo.toLowerCase();

        const rawQty = r.quantity_prs ?? r.qty ?? r.quantity ?? 0;
        const qty = Number(String(rawQty).replace(/,/g, '')) || 0;
        const actualShipDate = String(r.actual_ship_date ?? '').trim();
        const isArchived = Boolean(r.archived || r.is_archived || String(r.tab ?? '').toLowerCase().includes('archiv') || String(r.sheet ?? '').toLowerCase().includes('lưu'));
        const sourceSheet = isArchived ? 'Lưu trữ' : 'Đang theo dõi';

        const prev = lpShippedMap.get(key);
        if (prev) {
          lpShippedMap.set(key, {
            ...prev,
            qty: prev.qty + qty,
            actualShipDate: actualShipDate || prev.actualShipDate,
          });
        } else {
          lpShippedMap.set(key, {
            factory_po_number: fpo,
            qty,
            lpStatus: rawStatus,
            actualShipDate,
            sourceSheet,
          });
        }
      }

      // ── Dò thêm đơn ASP từ Shipment Tracking (delivery_notes + delivery_note_items) ──
      const [{ data: dnRows }, { data: dnItems }] = await Promise.all([
        supabase.from('delivery_notes').select('*'),
        supabase.from('delivery_note_items').select('*'),
      ]);

      const activeDnMap = new Map<string, { dnNo: string; dnDate: string }>();
      for (const dn of dnRows || []) {
        const status = String(dn.status || '').trim().toLowerCase();
        if (status === 'cancelled' || status === 'draft') continue;
        const dnNo = String(dn.dn_number || dn.dn_no || '');
        if (dnNo.startsWith('DRAFT-')) continue;
        const cust = String(dn.customer || '').trim().toUpperCase();
        if (cust !== 'ASP' && !cust.includes('ASP')) continue;
        activeDnMap.set(String(dn.id), {
          dnNo,
          dnDate: String(dn.delivery_date || dn.dn_date || ''),
        });
      }

      const aspShippedMap = new Map<string, { qty: number; lastDate: string }>();
      for (const item of dnItems || []) {
        const dnId = String(item.dn_id ?? item.delivery_note_id ?? '');
        const dnInfo = activeDnMap.get(dnId);
        if (!dnInfo) continue;
        const fpo = String(item.factory_po_number || item.factory_po || item.fpo || '').trim().toLowerCase();
        if (!fpo) continue;
        const q = Number(item.quantity_prs ?? item.qty ?? item.quantity_prs ?? item.pairs ?? 0);
        if (q <= 0) continue;
        const prev = aspShippedMap.get(fpo) || { qty: 0, lastDate: '' };
        const nextDate = dnInfo.dnDate > prev.lastDate ? dnInfo.dnDate : prev.lastDate;
        aspShippedMap.set(fpo, { qty: prev.qty + q, lastDate: nextDate });
      }

      if (lpShippedMap.size === 0 && aspShippedMap.size === 0) {
        showToast('err', 'Không tìm thấy PO nào có trạng thái Shipped trên Load Plan hoặc Completed trên Shipment Tracking (ASP).');
        return;
      }

      // Chi lay cac PO dang nam o tab Shipping Summary (chua Shipped va chua Cancelled)
      const candidates = records.filter(
        (r) => r.old_swed !== 'Shipped' && r.old_swed !== 'Cancelled'
      );

      const preview: typeof shippedPreviewRows = [];
      const defaultSelected = new Set<string>();

      for (const ss of candidates) {
        const fpo = (ss.factory_po_number || '').trim();
        if (!fpo) continue;
        const ssQty = Number(ss.quantity_prs ?? 0);
        const lp = lpShippedMap.get(fpo.toLowerCase());
        const asp = aspShippedMap.get(fpo.toLowerCase());

        if (lp) {
          const lpQty = lp.qty;
          const isMatch = ssQty === lpQty;
          preview.push({
            factory_po_number: fpo,
            invoice_no: String(ss.invoice_no ?? ''),
            ssQty,
            lpQty,
            lpStatus: lp.lpStatus,
            actualShipDate: lp.actualShipDate,
            sourceSheet: lp.sourceSheet,
            status: isMatch ? 'match' : 'qty_mismatch',
          });
          if (isMatch) {
            defaultSelected.add(fpo);
          }
          continue;
        }

        // Đơn ASP từ Shipment Tracking: chỉ Completed (qty >= ssQty) mới chuyển Shipped; Partial giữ lại ở SS
        if (asp && ssQty > 0 && asp.qty >= ssQty) {
          const isMatch = ssQty === asp.qty;
          preview.push({
            factory_po_number: fpo,
            invoice_no: String(ss.invoice_no ?? ''),
            ssQty,
            lpQty: asp.qty,
            lpStatus: 'Completed (ASP)',
            actualShipDate: asp.lastDate,
            sourceSheet: 'ASP DN',
            status: isMatch ? 'match' : 'qty_mismatch',
          });
          defaultSelected.add(fpo);
        }
      }

      // Tu dong dien bu actual_ship_date cho cac PO da o tab Shipped nhung dang bi trong ngay
      const missingDateShipped = records.filter(
        (r) => r.old_swed === 'Shipped' && !String(r.actual_ship_date ?? '').trim()
      );
      let backfilledCount = 0;
      const nowIsoBackfill = new Date().toISOString();
      for (const r of missingDateShipped) {
        const fpo = (r.factory_po_number || '').trim();
        if (!fpo) continue;
        const lp = lpShippedMap.get(fpo.toLowerCase());
        const asp = aspShippedMap.get(fpo.toLowerCase());
        const rawDate = lp?.actualShipDate || asp?.lastDate || '';
        const cleanDate = String(rawDate).trim().split(/[T\s]/)[0] || '';
        if (cleanDate) {
          const { error: bfErr } = await supabase
            .from('shipping_summary')
            .update({ actual_ship_date: cleanDate, updated_at: nowIsoBackfill })
            .eq('factory_po_number', fpo);
          if (!bfErr) backfilledCount++;
        }
      }
      if (backfilledCount > 0) {
        await loadData();
      }

      if (preview.length === 0) {
        if (backfilledCount > 0) {
          showToast('ok', `Đã tự động điền bù Actual Ship Date cho ${backfilledCount} PO ở tab Shipped.`);
        } else {
          showToast('ok', 'Tất cả PO Shipped trên Load Plan đã được chuyển sang Orders Shipped rồi.');
        }
        return;
      }

      const todayStr = new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }).replace(/ /g, '-');
      setShippedComment(`Synced as Shipped from Load Plan on ${todayStr}`);
      setShippedPreviewRows(preview);
      setShippedSelected(defaultSelected);
      setShippedModalOpen(true);
    } catch (err: unknown) {
      const e = err as { message?: string } | null;
      showToast('err', 'Lỗi tải dữ liệu Load Plan: ' + (e?.message || String(err)));
    } finally {
      setShippedLoading(false);
    }
  };

  const handleConfirmSyncShipped = async () => {
    const selectedList = Array.from(shippedSelected);
    if (selectedList.length === 0) {
      showToast('err', 'Vui lòng chọn ít nhất 1 PO để chuyển sang Shipped.');
      return;
    }

    setShippedSyncing(true);
    try {
      const note = shippedComment.trim();
      const nowIso = new Date().toISOString();

      for (const fpo of selectedList) {
        const current = records.find((r) => r.factory_po_number === fpo);
        const oldRemark = String(current?.remark ?? '').trim();
        const newRemark = note
          ? (oldRemark ? `${oldRemark} | [SHIPPED] ${note}` : `[SHIPPED] ${note}`)
          : oldRemark;

        const previewItem = shippedPreviewRows.find((p) => p.factory_po_number === fpo);
        const syncedDate = String(previewItem?.actualShipDate || '').trim().split(/[T\s]/)[0] || null;
        const updatePayload: Record<string, unknown> = {
          old_swed: 'Shipped',
          remark: newRemark || null,
          updated_at: nowIso,
        };
        if (syncedDate) {
          updatePayload.actual_ship_date = syncedDate;
        }
        const { error } = await supabase
          .from('shipping_summary')
          .update(updatePayload)
          .eq('factory_po_number', fpo);
        if (error) throw error;
      }

      setShippedModalOpen(false);
      await loadData();
      showToast('ok', `Đã chuyển ${selectedList.length} PO sang Orders Shipped.`);
    } catch (err: unknown) {
      const e = err as { message?: string; details?: string } | null;
      showToast('err', 'Lỗi cập nhật Orders Shipped: ' + (e?.message || e?.details || JSON.stringify(err)));
    } finally {
      setShippedSyncing(false);
    }
  };
  const handleConfirmSyncPackingLists = async () => {
    const matched = plPreviewRows.filter((r) => r.status === 'match' && r.recordId);
    if (matched.length === 0) {
      showToast('err', 'Không có PO nào khớp để cập nhật.');
      return;
    }
    setPlSyncing(true);
    try {
      let updated = 0;
      for (const row of matched) {
        const { error } = await supabase
          .from('shipping_summary')
          .update({
            ctns: row.ctns,
            nw_kgs: row.nw,
            gw_kgs: row.gw,
            cbm: row.cbm,
          })
          .eq('factory_po_number', row.factory_po_number);
        if (error) throw error;
        updated++;
      }
      setPlPreviewOpen(false);
      await loadData();
      showToast('ok', `Đã cập nhật ${updated} PO từ Packing List.`);
    } catch (err: unknown) {
      const e = err as { message?: string; details?: string; hint?: string } | null;
      const msg = e?.message || e?.details || e?.hint || JSON.stringify(err);
      console.error('Sync PL error:', err);
      showToast('err', 'Lỗi cập nhật Packing Data: ' + msg);
    } finally {
      setPlSyncing(false);
    }
  };

  const allVisibleSelected =
    visiblePopupVals.length > 0 && visiblePopupVals.every((v) => popupTempSelected.has(v));

  const filteredTotals = useMemo(() => {
    const totals: Record<number, number> = {};
    let totalQty = 0;
    let totalCtns = 0;
    let totalNw = 0;
    let totalGw = 0;
    let totalCbm = 0;

    for (const r of filtered) {
      totalQty += Number(r.quantity_prs ?? 0) || 0;
      totalCtns += Number((r as unknown as Record<string, unknown>).ctns ?? 0) || 0;
      totalNw += Number((r as unknown as Record<string, unknown>).nw_kgs ?? (r as unknown as Record<string, unknown>).n_w ?? 0) || 0;
      totalGw += Number((r as unknown as Record<string, unknown>).gw_kgs ?? (r as unknown as Record<string, unknown>).g_w ?? 0) || 0;
      totalCbm += Number((r as unknown as Record<string, unknown>).cbm ?? 0) || 0;

      const szMap = (r.sizes ?? {}) as Record<string, unknown>;
      for (let idx = SZ_START; idx < SZ_END; idx++) {
        const sizeName = ALL_HEADERS[idx];
        const v = Number(szMap[sizeName] ?? 0);
        if (Number.isFinite(v) && v !== 0) {
          totals[idx] = (totals[idx] || 0) + v;
        }
      }
    }
    totals[SZ_END] = totalQty;
    totals[SZ_END + 1] = totalCtns;
    totals[SZ_END + 2] = totalNw;
    totals[SZ_END + 3] = totalGw;
    totals[SZ_END + 4] = totalCbm;
    return totals;
  }, [filtered]);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 p-4 md:p-6">
      <div className="max-w-full mx-auto space-y-3">
        {/* Header & Toolbar */}
        <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-4 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h1 className="text-xl font-bold text-slate-900">{isVi ? 'Tổng hợp đơn hàng WSV' : 'WSV Shipping Portal'}</h1>
            <p className="text-xs text-slate-500">
              <b>{filtered.length}/{tabRecords.length}</b> {isVi ? 'dòng' : 'rows'} · {hasPermission('orders_summary', 'edit') && <>{isVi ? 'Nhấp đúp ô để sửa' : 'Double-click a cell to edit'} · </>}<b>Shift+Click</b> {isVi ? 'để chọn nhiều dòng' : 'to select range'}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">

            {hasPermission('orders_summary', 'load_invoice') && (
                <button
                  disabled={loadingLoadPlan}
                  onClick={handleLoadInvoiceFromLoadPlan}
                  title="Tự động lấy số Invoice từ Load Plan khớp theo khóa Factory PO + Quantity"
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-sky-600 text-white text-sm font-medium hover:bg-sky-700 disabled:opacity-50"
                >
                  <FileSpreadsheet className="w-4 h-4" />
                  {loadingLoadPlan ? (isVi ? 'Đang tải...' : 'Loading...') : (isVi ? 'Tải Invoice' : 'Load Invoice')}
                </button>
            )}
            {hasPermission('orders_summary', 'sync_shipped') && (
                <button
                  onClick={handleOpenSyncShippedModal}
                  disabled={shippedLoading}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg text-sm font-medium normal-case transition bg-teal-600 hover:bg-teal-700 text-white shadow-sm disabled:opacity-50 cursor-pointer"
                  title="Dò PO Shipped từ cả 2 sheet Đang theo dõi & Lưu trữ trên Load Plan"
                >
                  {shippedLoading ? (isVi ? 'Đang quét...' : 'Scanning...') : (isVi ? 'Đồng bộ Đã xuất' : 'Sync Shipped')}
                </button>
            )}

            {hasPermission('orders_summary', 'import_total_balance') && (
              <>
                <input ref={tbInputRef} type="file" accept=".xlsx,.xlsm,.xls" onChange={handleTotalBalanceUpload} className="hidden" />
                <button
                  onClick={() => tbInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-blue-600 text-white text-sm font-medium hover:bg-blue-700"
                >
                  <Upload className="w-4 h-4" /> {isVi ? 'Import Total Balance' : 'Import Total Balance'}
                </button>
              </>
            )}

            {hasPermission('orders_summary', 'load_packing_data') && (
              <button
                onClick={handleSyncFromPackingLists}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-indigo-600 text-white text-sm font-medium hover:bg-indigo-700 cursor-pointer"
              >
                <Package className="w-4 h-4" /> {isVi ? 'Lấy dữ liệu Packing' : 'Load Packing Data'}
              </button>
            )}

            {hasPermission('orders_summary', 'import_total_balance') && (
              <OrderDetailsDiffModal
                records={records}
                onUpdated={(updates) => {
                  const updateMap = new Map(updates.map((u) => [u.factory_po_number, u]));
                  setRecords((prev) =>
                    prev.map((r) => {
                      const u = updateMap.get(r.factory_po_number);
                      if (!u) return r;
                      return {
                        ...r,
                        ...(u.unit_price_usd !== undefined
                          ? { unit_price_usd: u.unit_price_usd ?? 0 }
                          : {}),
                        ...(u.final_destination_nxs !== undefined
                          ? { final_destination_nxs: u.final_destination_nxs }
                          : {}),
                      };
                    })
                  );
                  showToast('ok', `Đã cập nhật ${updates.length} FPO từ Nexus details!`);
                }}
              />
            )}
            {hasPermission('orders_summary', 'export_excel') && (
                <button
                  onClick={async () => {
                    if (checkedPOs.size === 0) {
                      setStatusMsg({ type: 'err', text: 'Chưa có dòng nào được chọn để xuất file.' });
                      return;
                    }
                    const selectedRows = filtered.filter((r) => checkedPOs.has(r.factory_po_number));
                    if (selectedRows.length === 0) {
                      setStatusMsg({ type: 'err', text: 'Chưa có dòng nào được chọn để xuất file.' });
                      return;
                    }
                    // === LUONG XUAT DELIVERY HISTORY CHUAN (ON tu Orders Summary, ASP tu DN, loc <= today) ===
                    const allSsRows: any[] = Array.isArray(records) && records.length > 0 ? records : selectedRows;
                    const poMetaMap = new Map<string, any>();
                    for (const r of allSsRows) {
                      const k = String(r.factory_po_number ?? r.fpo ?? '').trim().toUpperCase();
                      if (k && !poMetaMap.has(k)) poMetaMap.set(k, r);
                    }

                    const todayStr = new Date().toISOString().slice(0, 10);

                    const pickNum = (obj: any, keys: string[]): number => {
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

                    const pickStr = (obj: any, keys: string[]): string => {
                      if (!obj) return '';
                      for (const k of keys) {
                        const v = obj[k];
                        if (v !== undefined && v !== null && String(v).trim() !== '') {
                          return String(v).trim();
                        }
                      }
                      return '';
                    };

                    const qtyKeys = [
                      'total_qty', 'total_prs', 'total_pairs', 'qty_prs', 'quantity_prs',
                      'quantity', 'qty', 'shipped_qty', 'shipped_prs', 'shipped_pairs',
                      'delivered_qty', 'pairs', 'prs', 'order_qty', 'ss_qty', 'po_qty',
                    ];
                    const colorKeys = ['color_description', 'Color Description', 'color', 'color_way', 'colorway', 'colour', 'col'];
                    const modelKeys = [
                      'style_description', 'Style Description', 'model', 'model_name', 'style', 'style_name', 'style_code',
                      'article_name', 'article', 'product_name', 'item_name', 'description',
                    ];

                    const isAspOrder = (meta: any, dnInfo?: any): boolean => {
                      const buyer = pickStr(meta, ['buyer_name', 'buyer', 'customer']).toUpperCase();
                      const inv = pickStr(dnInfo, ['invoice_no', 'invoice_number']).toUpperCase() || pickStr(meta, ['invoice_number', 'invoice_no']).toUpperCase();
                      return buyer.includes('ASP') || inv.startsWith('ASP');
                    };

                    const [{ data: dnRows }, { data: dnItems }] = await Promise.all([
                      supabase.from('delivery_notes').select('*'),
                      supabase.from('delivery_note_items').select('*'),
                    ]);

                    // Log 1 ban ghi mau ra Console (F12) de doi chieu nhanh ten cot that neu can
                    if (allSsRows.length > 0) console.log('[Export] SS sample keys:', Object.keys(allSsRows[0]), allSsRows[0]);
                    if ((dnItems || []).length > 0) console.log('[Export] DN item sample keys:', Object.keys((dnItems as any[])[0]), (dnItems as any[])[0]);

                    const activeDnMap = new Map<string, any>();
                    for (const dn of (dnRows || []) as any[]) {
                      if (dn.status === 'Draft' || dn.status === 'Cancelled') continue;
                      activeDnMap.set(String(dn.id), dn);
                    }

                    const dnGroupedByFpo = new Map<string, any[]>();
                    for (const item of (dnItems || []) as any[]) {
                      const dnId = String(item.dn_id ?? item.delivery_note_id ?? '');
                      const dnInfo = activeDnMap.get(dnId);
                      if (!dnInfo) continue;

                      const shipDate = String(dnInfo.delivery_date ?? '').slice(0, 10);
                      if (shipDate && shipDate > todayStr) continue; // Loc tu dau den ngay hien tai

                      const fpoKey = pickStr(item, ['fpo', 'factory_po', 'factory_po_number', 'po_number']).toUpperCase();
                      if (!fpoKey) continue;

                      const list = dnGroupedByFpo.get(fpoKey) || [];
                      list.push({ item, dnInfo, shipDate });
                      dnGroupedByFpo.set(fpoKey, list);
                    }

                    const historyRows: Array<Record<string, any>> = [];
                    const seenAspFpo = new Set<string>();

                    // 1) Don hang ASP: do qua trang DN, lay toan bo cac ngay giao hang <= today
                    for (const [fpoKey, entries] of dnGroupedByFpo.entries()) {
                      const meta = poMetaMap.get(fpoKey) || {};
                      if (!isAspOrder(meta, entries[0]?.dnInfo)) continue;

                      seenAspFpo.add(fpoKey);
                      const orderQty = pickNum(meta, qtyKeys);
                      const shippedTotal = entries.reduce((sum, e) => sum + pickNum(e.item, qtyKeys), 0);
                      const metaStatus = String(meta.old_swed || '').trim().toLowerCase();
                      const poStatus =
                        metaStatus === 'shipped' || (orderQty > 0 && shippedTotal >= orderQty)
                          ? 'Completed'
                          : shippedTotal > 0
                          ? 'Partial'
                          : 'Not yet';

                      entries.sort((a, b) => String(a.shipDate).localeCompare(String(b.shipDate)));

                      entries.forEach((e, idx) => {
                        historyRows.push({
                          poCategory: pickStr(meta, ['po_category', 'category']) || pickStr(e.item, ['po_category', 'category']) || 'Bulk',
                          invoiceNo: pickStr(e.dnInfo, ['invoice_no', 'invoice_number']) || pickStr(meta, ['invoice_number', 'invoice_no']),
                          fpo: pickStr(meta, ['factory_po_number', 'fpo']) || fpoKey,
                          customerPo: pickStr(meta, ['customer_po_number', 'po_number']) || pickStr(e.item, ['customer_po', 'po_number']),
                          buyerItem: pickStr(meta, ['buyer_item_number', 'buyer_item']) || pickStr(e.item, ['buyer_item_number', 'buyer_item']),
                          color: pickStr(meta, colorKeys) || pickStr(e.item, colorKeys),
                          model: pickStr(meta, modelKeys) || pickStr(e.item, modelKeys),
                          gender: pickStr(meta, ['gender']) || pickStr(e.item, ['gender']),
                          batchNo: idx + 1,
                          dnNo: pickStr(e.dnInfo, ['dn_number', 'dn_no']),
                          actualShipDate: e.shipDate,
                          shippedQty: pickNum(e.item, qtyKeys),
                          ctns: e.item.ctns ?? e.item.cartons ?? e.item.total_ctns ?? '',
                          poStatus,
                        });
                      });
                    }

                    // 2) Don hang ON (va cac PO Shipped khac tren Orders Summary khong phai ASP)
                    for (const r of allSsRows) {
                      if (String(r.old_swed || '').trim() !== 'Shipped') continue;
                      const fpoKey = String(r.factory_po_number ?? r.fpo ?? '').trim().toUpperCase();
                      if (!fpoKey || seenAspFpo.has(fpoKey)) continue;

                      const shipDate = String(r.actual_ship_date ?? r.invoice_date ?? '').slice(0, 10);
                      if (shipDate && shipDate > todayStr) continue; // Loc tu dau den ngay hien tai

                      const dnList = dnGroupedByFpo.get(fpoKey) || [];
                      historyRows.push({
                        poCategory: pickStr(r, ['po_category', 'category']) || 'Bulk',
                        invoiceNo: pickStr(r, ['invoice_number', 'invoice_no']),
                        fpo: pickStr(r, ['factory_po_number', 'fpo']) || fpoKey,
                        customerPo: pickStr(r, ['customer_po_number', 'po_number']),
                        buyerItem: pickStr(r, ['buyer_item_number', 'buyer_item']),
                        color: pickStr(r, colorKeys),
                        model: pickStr(r, modelKeys),
                        gender: pickStr(r, ['gender']),
                        batchNo: 1,
                        dnNo: dnList.length > 0 ? pickStr(dnList[0].dnInfo, ['dn_number', 'dn_no']) : '',
                        actualShipDate: shipDate,
                        shippedQty: pickNum(r, qtyKeys),
                        ctns: r.ctns ?? r.cartons ?? (dnList[0]?.item?.ctns ?? ''),
                        poStatus: 'Completed',
                      });
                    }

                    // 3) Sort theo Actual Ship Date tang dan -> DN No. -> Factory PO
                    historyRows.sort((a, b) => {
                      const d = String(a.actualShipDate).localeCompare(String(b.actualShipDate));
                      if (d !== 0) return d;
                      const dn = String(a.dnNo).localeCompare(String(b.dnNo));
                      if (dn !== 0) return dn;
                      return String(a.fpo).localeCompare(String(b.fpo));
                    });

                    exportShippingSummary(selectedRows, 'xlsx', historyRows);
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-emerald-600 text-white text-sm font-medium hover:bg-emerald-700"
                >
                  <Download className="w-4 h-4" /> {isVi ? 'Xuất Excel' : 'Export Excel'}
                </button>

            )}
            {hasPermission('orders_summary', 'export_csv') && (
                <button
                  onClick={() => {
                    if (checkedPOs.size === 0) {
                      setStatusMsg({ type: 'err', text: 'Chưa có dòng nào được chọn để xuất file.' });
                      return;
                    }
                    const selectedRows = filtered.filter((r) => checkedPOs.has(r.factory_po_number));
                    if (selectedRows.length === 0) {
                      setStatusMsg({ type: 'err', text: 'Chưa có dòng nào được chọn để xuất file.' });
                      return;
                    }
                    exportShippingSummary(selectedRows, 'csv');
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg border border-slate-300 bg-white text-slate-700 text-sm font-medium hover:bg-slate-50"
                >
                  CSV
                </button>
            )}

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
              {isVi ? 'Đơn chờ xuất' : 'Shipping Summary'} ({summaryCount})
            </button>
            <button
              onClick={() => setActiveTab('shipped')}
              className={`px-4 py-2 rounded-lg text-sm font-semibold transition ${
                activeTab === 'shipped'
                  ? 'bg-emerald-600 text-white shadow-sm'
                  : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-100'
              }`}
            >
              {isVi ? 'Đã xuất hàng' : 'Shipped'} ({shippedCount})
            </button>

            <button
              onClick={() => setActiveTab('cancelled')}
              className={`px-4 py-2 rounded-lg text-sm font-semibold transition ${
                activeTab === 'cancelled'
                  ? 'bg-rose-600 text-white shadow-sm'
                  : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-100'
              }`}
            >
              {isVi ? 'Đã hủy' : 'Cancelled'} ({cancelledCount})
            </button>
          </div>

          {checkedPOs.size > 0 && (hasPermission('orders_summary', 'move_status') || hasPermission('orders_summary', 'bulk_edit') || hasPermission('orders_summary', 'delete')) && (
            <div className="flex flex-wrap items-center gap-2">
              {hasPermission('orders_summary', 'move_status') && (
                activeTab === 'summary' ? (
                  <button
                    disabled={processingPOs}
                    onClick={() => moveSelectedPOs('shipped')}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-normal text-white bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50"
                  >
                    <ArrowRightCircle className="w-4 h-4" />
                    To shipped ({checkedPOs.size})
                  </button>
                ) : (
                  <button
                    disabled={processingPOs}
                    onClick={() => moveSelectedPOs('summary')}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-normal text-white bg-amber-600 hover:bg-amber-700 disabled:opacity-50"
                  >
                    <RotateCcw className="w-4 h-4" />
                    Restore ({checkedPOs.size})
                  </button>
                )
              )}

              {hasPermission('orders_summary', 'bulk_edit') && (
                <button
                  disabled={processingPOs}
                  onClick={() => setBulkEditOpen(true)}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-normal text-white bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50"
                >
                  Bulk Edit ({checkedPOs.size})
                </button>
              )}

              {hasPermission('orders_summary', 'move_status') && activeTab !== 'cancelled' && (
                <button
                  disabled={processingPOs}
                  onClick={() => {
                    setReasonText('');
                    setReasonModal({ action: 'cancel' });
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-normal text-white bg-rose-600 hover:bg-rose-700 disabled:opacity-50"
                >
                  <Ban className="w-4 h-4" />
                  Cancel ({checkedPOs.size})
                </button>
              )}

              {hasPermission('orders_summary', 'delete') && (
                <button
                  disabled={processingPOs}
                  onClick={() => {
                    setReasonText('');
                    setReasonModal({ action: 'delete' });
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-normal text-white bg-slate-800 hover:bg-slate-900 disabled:opacity-50"
                >
                  <Trash2 className="w-4 h-4" />
                  Delete ({checkedPOs.size})
                </button>
              )}
            </div>
          )}
        </div>

        {/* Bulk Edit Modal */}
        {bulkEditOpen && (
          <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4">
            <div className="bg-white rounded-xl shadow-xl w-full max-w-md border border-slate-200">
              <div className="p-4 border-b border-slate-200 flex items-center justify-between">
                <h3 className="text-base font-bold text-slate-900">
                  Bulk Edit ({checkedPOs.size} dòng đã chọn)
                </h3>
                <button
                  onClick={() => { setBulkEditOpen(false); setBulkEditSearch(''); }}
                  className="text-slate-400 hover:text-slate-600 text-lg leading-none"
                >
                  ×
                </button>
              </div>
              <div className="p-4 space-y-4">
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">
                    Chọn cột cần cập nhật
                  </label>
                  <input
                    type="text"
                    value={bulkEditSearch}
                    onChange={(e) => {
                      const q = e.target.value;
                      setBulkEditSearch(q);
                      const kw = q.trim().toLowerCase();
                      if (kw) {
                        const firstMatch = Object.values(EDITABLE_FIELD_MAP).find(
                          (m) =>
                            m.label.toLowerCase().includes(kw) ||
                            String(m.field).toLowerCase().includes(kw)
                        );
                        if (firstMatch) {
                          setBulkEditField(String(firstMatch.field));
                        }
                      }
                    }}
                    placeholder="Gõ tên cột để tìm nhanh..."
                    className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm mb-2 focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  />
                  <select
                    value={bulkEditField}
                    onChange={(e) => setBulkEditField(e.target.value)}
                    className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  >
                    {Object.values(EDITABLE_FIELD_MAP)
                      .filter((m) => {
                        const kw = bulkEditSearch.trim().toLowerCase();
                        return (
                          !kw ||
                          m.label.toLowerCase().includes(kw) ||
                          String(m.field).toLowerCase().includes(kw)
                        );
                      })
                      .map((m) => (
                        <option key={String(m.field)} value={String(m.field)}>
                          {m.label}
                        </option>
                      ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">
                    Giá trị mới
                  </label>
                  <input
                    type={Object.values(EDITABLE_FIELD_MAP).find((m) => String(m.field) === bulkEditField)?.type || 'text'}
                    value={bulkEditValue}
                    onChange={(e) => setBulkEditValue(e.target.value)}
                    placeholder="Nhập giá trị mới (để trống nếu muốn xóa trắng)"
                    className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  />
                </div>
              </div>
              <div className="p-4 border-t border-slate-200 flex justify-end gap-2">
                <button
                  onClick={() => { setBulkEditOpen(false); setBulkEditSearch(''); }}
                  className="px-4 py-2 rounded-lg border border-slate-300 text-sm hover:bg-slate-50"
                >
                  Hủy
                </button>
                <button
                  disabled={processingPOs}
                  onClick={handleBulkEdit}
                  className="px-4 py-2 rounded-lg bg-indigo-600 text-white text-sm font-semibold hover:bg-indigo-700 disabled:opacity-50"
                >
                  Áp dụng cho {checkedPOs.size} dòng
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Status Toast */}
        {statusMsg && (
          <div
            className={`fixed top-4 right-4 z-[9999] shadow-lg px-3.5 py-2 rounded-lg text-sm inline-flex items-center gap-2 ${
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
                placeholder={isVi ? 'Tìm Factory PO, Customer PO, Invoice, Quốc gia...' : 'Search Factory PO, Customer PO, Invoice, Country...'}
                className="w-full pl-9 pr-3 py-2 rounded-lg border border-slate-300 bg-white text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
              />
            </div>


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
              {hideInvoice ? (isVi ? 'Hiện Invoice' : 'Show Invoice') : (isVi ? 'Ẩn Invoice' : 'Hide Invoice')}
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
              {hideSizes ? (isVi ? 'Hiện Size' : 'Show Sizes') : (isVi ? 'Ẩn Size' : 'Hide Sizes')}
            </button>
          </div>
        </div>

        {/* Data Grid */}
        <div className="bg-white rounded-xl shadow-sm border border-slate-300 overflow-auto max-h-[72vh] select-none">
          <table ref={tableRef} className="w-max min-w-full text-xs border-separate border-spacing-0 table-fixed">
            <thead className="bg-slate-100 text-slate-700 sticky top-0 z-20">
              <tr className="bg-white text-[11px]">
                <th
                  style={{ width: CHECK_COL_WIDTH, minWidth: CHECK_COL_WIDTH, left: 0 }}
                  className="p-1 bg-white sticky z-30"
                />
                {visibleColIndices.map((origIdx, visualIdx) => {
                  const isSize = origIdx >= SZ_START && origIdx < SZ_END;
                  const isQty = origIdx === SZ_END;
                  const isCtns = origIdx === SZ_END + 1;
                  const isNw = origIdx === SZ_END + 2;
                  const isGw = origIdx === SZ_END + 3;
                  const isCbm = origIdx === SZ_END + 4;
                  const isTotalCol = isSize || isQty || isCtns || isNw || isGw || isCbm;
                  const isFrozen = origIdx <= FREEZE_END_COL;
                  const w = getColWidthPx(origIdx);
                  const val = filteredTotals[origIdx] ?? 0;

                  const tdStyle: React.CSSProperties = isFrozen
                    ? { left: stickyLeftMap[origIdx], width: w, minWidth: w, maxWidth: w }
                    : { width: w, minWidth: w, maxWidth: w };

                  let displayText = '';
                  if (isTotalCol && val !== 0) {
                    if (isNw || isGw) {
                      displayText = val.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
                    } else if (isCbm) {
                      displayText = val.toLocaleString('en-US', { minimumFractionDigits: 3, maximumFractionDigits: 3 });
                    } else {
                      displayText = Math.round(val).toLocaleString('en-US');
                    }
                  }

                  return (
                    <th
                      key={`total-${origIdx}`}
                      style={tdStyle}
                      onMouseDown={(e) => handleCellMouseDown(-2, visualIdx, e)}
                      onMouseEnter={() => handleCellMouseEnter(-2, visualIdx)}
                      className={`px-1.5 py-1 bg-white whitespace-nowrap cursor-cell select-none ${
                        isTotalCol ? 'text-right font-bold text-blue-700' : ''
                      } ${isFrozen ? 'sticky z-30' : ''}`}
                    >
                      {displayText}
                    </th>
                  );
                })}
              </tr>
              <tr>
                <th
                  style={{ width: CHECK_COL_WIDTH, minWidth: CHECK_COL_WIDTH, left: 0 }}
                  className="p-1 border-t border-b border-r border-slate-300 bg-slate-200 text-center align-middle sticky top-0 z-30"
                >
                  <input
                    type="checkbox"
                    checked={allFilteredChecked}
                    onChange={toggleCheckAll}
                    title={allFilteredChecked ? 'Bỏ chọn tất cả' : 'Chọn tất cả dòng đang hiển thị'}
                    className="w-3.5 h-3.5 accent-emerald-500 cursor-pointer"
                  />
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
                      className={`p-1.5 border-t border-b border-r border-slate-300 align-middle cursor-cell ${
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
                  <b>{diffItems.filter((d) => d.status === 'changed').length}</b> | Shipped:{' '}
                  <b className="text-blue-600">{diffItems.filter((d) => d.status === 'moved_shipped').length}</b> | Cancelled:{' '}
                  <b className="text-orange-600">{diffItems.filter((d) => d.status === 'moved_cancelled').length}</b> | Removed:{' '}
                  <b className="text-rose-600">{diffItems.filter((d) => d.status === 'removed').length}</b> | Same:{' '}
                  <b>{diffItems.filter((d) => d.status === 'same').length}</b>
                </p>
              </div>
              <button onClick={() => setDiffItems(null)} className="text-slate-500 hover:text-slate-800">
                ✕
              </button>
            </div>

            <div className="p-4 overflow-y-auto space-y-2 flex-1">
              {[...diffItems]
                .sort((a, b) => {
                  const rank = (s: string) =>
                    s === 'new' ? 0 : s === 'changed' ? 1 : s === 'same' ? 3 : 2;
                  const rDiff = rank(a.status) - rank(b.status);
                  if (rDiff !== 0) return rDiff;
                  return String(a.factory_po_number ?? '').localeCompare(
                    String(b.factory_po_number ?? ''),
                    undefined,
                    { numeric: true, sensitivity: 'base' }
                  );
                })
                .map((item) => (
                <div
                  key={item.factory_po_number}
                  className={`p-3 rounded-lg border text-sm ${
                    item.status === 'new'
                      ? 'bg-emerald-50 border-emerald-200'
                      : item.status === 'changed'
                      ? 'bg-amber-50 border-amber-200'
                      : item.status === 'moved_shipped'
                      ? 'bg-blue-50 border-blue-200'
                      : item.status === 'moved_cancelled'
                      ? 'bg-orange-50 border-orange-200'
                      : item.status === 'removed'
                      ? 'bg-rose-50 border-rose-200'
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
                          : item.status === 'moved_shipped'
                          ? 'bg-blue-600 text-white'
                          : item.status === 'moved_cancelled'
                          ? 'bg-orange-500 text-white'
                          : item.status === 'removed'
                          ? 'bg-rose-600 text-white'
                          : 'bg-slate-400 text-white'
                      }`}
                    >
                      {item.status === 'moved_shipped' ? 'SHIPPED' : item.status === 'moved_cancelled' ? 'CANCELLED' : item.status.toUpperCase()}
                    </span>
                    {item.note && (
                      <span className="text-xs text-slate-600 italic">{item.note}</span>
                    )}
                  </div>
                  {item.status !== 'same' && (() => {
                    const inc: any = item.incoming || {};
                    const existing: any = records.find((r: any) => String(r.factory_po_number ?? '').trim() === String(item.factory_po_number ?? '').trim()) || {};
                    const changedLabels = new Set((item.changes || []).map((c: any) => String(c.label ?? '').trim().toLowerCase()));
                    const isChanged = (keys: string[]) => keys.some((k) => {
                      for (const lbl of changedLabels) {
                        if (lbl.includes(k)) return true;
                      }
                      return false;
                    });
                    const infoParts: string[] = [];
                    const poVal = inc.po_number ?? existing.po_number;
                    const itemVal = inc.buyer_item_number ?? existing.buyer_item_number;
                    const whVal = inc.warehouse_code ?? existing.warehouse_code;
                    const modeVal = inc.shipment_method ?? existing.shipment_method;
                    const qtyVal = inc.quantity_prs ?? existing.quantity_prs;

                    if (poVal && !isChanged(['customer po', 'po number', 'po #'])) infoParts.push('PO: ' + poVal);
                    if (itemVal && !isChanged(['buyer item', 'item'])) infoParts.push('Item: ' + itemVal);
                    if (whVal && !isChanged(['warehouse', 'wh'])) infoParts.push('WH: ' + whVal);
                    if (modeVal && !isChanged(['mode', 'shipment method', 'ship method'])) infoParts.push('Mode: ' + modeVal);
                    if (qtyVal !== undefined && qtyVal !== null && qtyVal !== '' && !isChanged(['quantity', 'qty'])) infoParts.push('Qty: ' + qtyVal);

                    if (infoParts.length === 0) return null;
                    return (
                      <div className="mt-1 ml-6 text-xs text-slate-600 font-medium">
                        {infoParts.join(' | ')}
                      </div>
                    );
                  })()}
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
                    const isLocked = key === 'factory_po_number' || !hasPermission('orders_summary', 'edit');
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
                {hasPermission('orders_summary', 'edit') ? 'Hủy' : 'Đóng'}
              </button>
              {hasPermission('orders_summary', 'edit') && (
                <button
                  type="button"
                  disabled={poModalSaving}
                  onClick={handleSavePoModal}
                  className="px-4 py-1.5 text-xs font-semibold rounded-lg bg-blue-600 text-white hover:bg-blue-700 disabled:opacity-60"
                >
                  {poModalSaving ? 'Đang lưu...' : 'Lưu thay đổi'}
                </button>
              )}
            </div>
          </div>
        </div>
      )}

      {plPreviewOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4">
          <div className="w-full max-w-4xl rounded-xl bg-white shadow-xl border border-slate-200 overflow-hidden flex flex-col max-h-[85vh]">
            <div className="flex items-center justify-between px-5 py-4 border-b border-slate-200 bg-slate-50">
              <div>
                <h3 className="text-base font-semibold text-slate-900">Đối chiếu Packing Data</h3>
                <p className="text-xs text-slate-600 mt-0.5">
                  Tổng: <b>{plPreviewRows.length}</b> PO | Khớp: <b className="text-emerald-700">{plPreviewRows.filter((r) => r.status === 'match').length}</b> | Lệch/Thiếu: <b className="text-red-600">{plPreviewRows.filter((r) => r.status !== 'match').length}</b>
                </p>
              </div>
              <button
                onClick={() => setPlPreviewOpen(false)}
                className="text-slate-400 hover:text-slate-700 text-xl leading-none cursor-pointer px-2"
              >
                ×
              </button>
            </div>
            <div className="overflow-auto flex-1">
              <table className="w-full text-xs text-left border-collapse">
                <thead className="sticky top-0 bg-slate-100 text-slate-700 border-b border-slate-200">
                  <tr>
                    <th className="px-3 py-2 font-semibold">Factory PO</th>
                    <th className="px-3 py-2 font-semibold text-right">SL Summary</th>
                    <th className="px-3 py-2 font-semibold text-right">SL Packing</th>
                    <th className="px-3 py-2 font-semibold text-right">CTNS</th>
                    <th className="px-3 py-2 font-semibold text-right">N.W</th>
                    <th className="px-3 py-2 font-semibold text-right">G.W</th>
                    <th className="px-3 py-2 font-semibold text-right">CBM</th>
                    <th className="px-3 py-2 font-semibold">Trạng thái</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {plPreviewRows.map((row) => (
                    <tr key={row.factory_po_number} className={row.status === 'match' ? 'hover:bg-slate-50' : 'bg-red-50/40'}>
                      <td className="px-3 py-2 font-medium text-slate-900">{row.factory_po_number}</td>
                      <td className="px-3 py-2 text-right">{row.ssQty}</td>
                      <td className="px-3 py-2 text-right">{row.status === 'missing_pl' ? '-' : row.plQty}</td>
                      <td className="px-3 py-2 text-right">{row.ctns ?? '-'}</td>
                      <td className="px-3 py-2 text-right">{row.nw ?? '-'}</td>
                      <td className="px-3 py-2 text-right">{row.gw ?? '-'}</td>
                      <td className="px-3 py-2 text-right">{row.cbm ?? '-'}</td>
                      <td className="px-3 py-2">
                        {row.status === 'match' ? (
                          <span className="inline-flex px-2 py-0.5 rounded bg-emerald-100 text-emerald-800 font-medium">Khớp</span>
                        ) : (
                          <span className="inline-flex px-2 py-0.5 rounded bg-red-100 text-red-700 font-medium">{row.note}</span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-slate-200 bg-slate-50">
              <button
                onClick={() => setPlPreviewOpen(false)}
                className="px-4 py-2 rounded-lg border border-slate-300 bg-white text-sm font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
              >
                Đóng
              </button>
              <button
                onClick={handleConfirmSyncPackingLists}
                disabled={plSyncing || plPreviewRows.filter((r) => r.status === 'match').length === 0}
                className="px-4 py-2 rounded-lg bg-indigo-600 text-white text-sm font-medium hover:bg-indigo-700 disabled:opacity-50 cursor-pointer"
              >
                {plSyncing ? 'Đang cập nhật...' : `Xác nhận cập nhật (${plPreviewRows.filter((r) => r.status === 'match').length} PO)`}
              </button>
            </div>
          </div>
        </div>
      )}
      {shippedModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4">
          <div className="w-full max-w-4xl rounded-xl bg-white shadow-xl border border-slate-200 overflow-hidden flex flex-col max-h-[85vh]">
            <div className="flex items-center justify-between px-5 py-4 border-b border-slate-200 bg-slate-50">
              <div>
                <h3 className="text-base font-semibold text-slate-900">
                  Xác nhận chuyển PO Shipped từ Load Plan
                </h3>
                <p className="text-xs text-slate-600 mt-0.5">
                  Quét từ cả Đang theo dõi &amp; Lưu trữ • Tìm thấy: <b>{shippedPreviewRows.length}</b> PO |
                  Khớp SL: <b className="text-emerald-700">{shippedPreviewRows.filter((r) => r.status === 'match').length}</b> |
                  Lệch SL: <b className="text-rose-600">{shippedPreviewRows.filter((r) => r.status === 'qty_mismatch').length}</b>
                </p>
              </div>
              <button
                onClick={() => setShippedModalOpen(false)}
                className="text-slate-400 hover:text-slate-700 text-xl leading-none cursor-pointer px-2"
              >
                ×
              </button>
            </div>

            <div className="px-5 py-3 border-b border-slate-200 bg-white">
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Comment / Remark ghi kèm khi chuyển sang Orders Shipped:
              </label>
              <input
                type="text"
                value={shippedComment}
                onChange={(e) => setShippedComment(e.target.value)}
                placeholder="VD: Synced as Shipped from Load Plan on 19-Dec-2026 hoặc lý do chuyển Shipped..."
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500"
              />
            </div>

            <div className="overflow-auto flex-1">
              <table className="w-full text-xs border-collapse">
                <thead className="sticky top-0 bg-slate-100 text-slate-700">
                  <tr>
                    <th className="p-2.5 text-center w-10">
                      <input
                        type="checkbox"
                        checked={shippedPreviewRows.length > 0 && shippedSelected.size === shippedPreviewRows.length}
                        onChange={(e) => {
                          if (e.target.checked) {
                            setShippedSelected(new Set(shippedPreviewRows.map((r) => r.factory_po_number)));
                          } else {
                            setShippedSelected(new Set());
                          }
                        }}
                        className="w-3.5 h-3.5 accent-emerald-600 cursor-pointer"
                      />
                    </th>
                    <th className="p-2.5 text-left font-semibold">Factory PO</th>
                    <th className="p-2.5 text-left font-semibold">Invoice</th>
                    <th className="p-2.5 text-right font-semibold">SL SS</th>
                    <th className="p-2.5 text-right font-semibold">SL Load Plan</th>
                    <th className="p-2.5 text-center font-semibold">Sheet LP</th>
                    <th className="p-2.5 text-center font-semibold">Ship Date</th>
                    <th className="p-2.5 text-left font-semibold">Đối chiếu</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {shippedPreviewRows.map((r) => {
                    const checked = shippedSelected.has(r.factory_po_number);
                    return (
                      <tr key={r.factory_po_number} className={checked ? 'bg-emerald-50/50' : 'hover:bg-slate-50'}>
                        <td className="p-2.5 text-center">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => {
                              setShippedSelected((prev) => {
                                const next = new Set(prev);
                                if (next.has(r.factory_po_number)) next.delete(r.factory_po_number);
                                else next.add(r.factory_po_number);
                                return next;
                              });
                            }}
                            className="w-3.5 h-3.5 accent-emerald-600 cursor-pointer"
                          />
                        </td>
                        <td className="p-2.5 font-semibold text-slate-900">{r.factory_po_number}</td>
                        <td className="p-2.5 text-slate-600">{r.invoice_no || '-'}</td>
                        <td className="p-2.5 text-right">{r.ssQty}</td>
                        <td className="p-2.5 text-right">{r.lpQty}</td>
                        <td className="p-2.5 text-center text-slate-600">{r.sourceSheet}</td>
                        <td className="p-2.5 text-center text-slate-600">{r.actualShipDate || '-'}</td>
                        <td className="p-2.5">
                          {r.status === 'match' ? (
                            <span className="inline-flex px-2 py-0.5 rounded bg-emerald-100 text-emerald-800 font-medium">
                              Khớp ({r.lpStatus})
                            </span>
                          ) : (
                            <span className="inline-flex px-2 py-0.5 rounded bg-rose-100 text-rose-700 font-medium">
                              Lệch SL ({r.ssQty} ≠ {r.lpQty})
                            </span>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-slate-200 bg-slate-50">
              <button
                onClick={() => setShippedModalOpen(false)}
                className="px-4 py-2 rounded-lg border border-slate-300 bg-white text-sm font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
              >
                Hủy
              </button>
              <button
                onClick={handleConfirmSyncShipped}
                disabled={shippedSyncing || shippedSelected.size === 0}
                className="px-4 py-2 rounded-lg bg-emerald-600 text-white text-sm font-semibold hover:bg-emerald-700 disabled:opacity-50 cursor-pointer"
              >
                {shippedSyncing ? 'Đang chuyển...' : `Xác nhận chuyển Shipped (${shippedSelected.size} PO)`}
              </button>
            </div>
          </div>
        </div>
      )}    </div>
  );
}