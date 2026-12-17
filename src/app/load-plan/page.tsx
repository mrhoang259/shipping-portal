'use client';

import { useEffect, useMemo, useRef, useState } from 'react';
import {
  Upload,
  FileSpreadsheet,
  Download,
  Search,
  CheckCircle2,
  AlertTriangle,
  ClipboardPaste,
  Columns3,
  Filter,
  RotateCcw,
  X,
} from 'lucide-react';
import {
  LoadPlanRow,
  ImportedHeaderInfo,
  LoadPlanSchemaCheck,
  parseFinalLoadPlanWithSchema,
  exportFinalLoadPlan,
  exportShipmentReport,
  exportShipmentSchedule,
  exportWeeklyLoadingPlan,
  formatDateDisplay,
  formatDateTimeDisplay,
  calcSwedMonth,
  calcDeadlineBooking,
  calcVbWarning,
} from '@/lib/loadPlanExcel';

type EditableField = Exclude<
  keyof LoadPlanRow,
  'id' | 'factory_po_number' | 'swed_month' | 'deadline_booking' | 'vb_status_warning' | 'total_fob_amount' | 'nexus_invoice_amount'
>;

interface ColDef {
  key: keyof LoadPlanRow;
  label: string;
  group: 'Booking / Docs' | 'Order / Cargo' | 'Schedule / Finance' | 'Vessel / Container';
  headerBg: string;
  headerFg: string;
  cellBg?: string;
  editable?: boolean;
  type?: 'text' | 'number' | 'date' | 'datetime';
  decimals?: number;
  align?: 'left' | 'right';
  defaultHidden?: boolean;
}

const BASE_COLS: ColDef[] = [
  { key: 'swed_month', label: 'SWED month', group: 'Booking / Docs', headerBg: '#e2e8f0', headerFg: '#0f172a', cellBg: '#f8fafc', type: 'text' },
  { key: 'invoice_number', label: 'Invoice number', group: 'Booking / Docs', headerBg: '#dbeafe', headerFg: '#1e3a8a', editable: true, type: 'text' },
  { key: 'invoice_date', label: 'Invoice date', group: 'Booking / Docs', headerBg: '#dbeafe', headerFg: '#1e3a8a', editable: true, type: 'date' },
  { key: 'nexus_invoice_status', label: 'Nexus Invoice status', group: 'Booking / Docs', headerBg: '#e0e7ff', headerFg: '#312e81', editable: true, type: 'text', defaultHidden: true },
  { key: 'pp_number', label: 'Packing Plan Number (PP#)', group: 'Booking / Docs', headerBg: '#fef3c7', headerFg: '#78350f', editable: true, type: 'text' },
  { key: 'sscc_scanning', label: 'SSCC scanning', group: 'Booking / Docs', headerBg: '#fef3c7', headerFg: '#78350f', editable: true, type: 'text', defaultHidden: true },
  { key: 'deadline_booking', label: 'Deadline booking', group: 'Booking / Docs', headerBg: '#fee2e2', headerFg: '#991b1b', cellBg: '#fff5f5', type: 'date' },
  { key: 'vb_status_warning', label: 'VB status warning', group: 'Booking / Docs', headerBg: '#ffedd5', headerFg: '#9a3412', type: 'text' },
  { key: 'vendor_booking_no', label: 'Vendor Booking No. (PTS#)', group: 'Booking / Docs', headerBg: '#fef3c7', headerFg: '#78350f', editable: true, type: 'text' },
  { key: 'pts_status', label: 'PTS status', group: 'Booking / Docs', headerBg: '#fef3c7', headerFg: '#78350f', editable: true, type: 'text', defaultHidden: true },
  { key: 'pts_created_date', label: 'PTS Created date', group: 'Booking / Docs', headerBg: '#fef3c7', headerFg: '#78350f', editable: true, type: 'date', defaultHidden: true },
  { key: 'nexus_booking_tp', label: 'Nexus booking (TP#)', group: 'Booking / Docs', headerBg: '#e0f2fe', headerFg: '#0c4a6e', editable: true, type: 'text', defaultHidden: true },
  { key: 'forwarder_name', label: 'Forwarder name (LSP)', group: 'Booking / Docs', headerBg: '#e0f2fe', headerFg: '#0c4a6e', editable: true, type: 'text' },
  { key: 'forwarder_booking_no', label: 'Forwarder booking#', group: 'Booking / Docs', headerBg: '#e0f2fe', headerFg: '#0c4a6e', editable: true, type: 'text' },
  { key: 'fwd_booking_received_date', label: 'FWD booking received date', group: 'Booking / Docs', headerBg: '#e0f2fe', headerFg: '#0c4a6e', editable: true, type: 'date', defaultHidden: true },
  { key: 'forwarder_bl_no', label: 'Forwarder B/L#', group: 'Booking / Docs', headerBg: '#e0f2fe', headerFg: '#0c4a6e', editable: true, type: 'text', defaultHidden: true },
  { key: 'cutoff_time', type: 'datetime', label: "Cut off time (LSP's booking)", group: 'Booking / Docs', headerBg: '#fef9c3', headerFg: '#713f12', editable: true, defaultHidden: true },
  { key: 'shipment_status', label: 'Shipment status', group: 'Booking / Docs', headerBg: '#dcfce7', headerFg: '#14532d', editable: true, type: 'text' },
  { key: 'nexus_pl_no', label: 'Nexus packing list no.', group: 'Booking / Docs', headerBg: '#e0e7ff', headerFg: '#312e81', editable: true, type: 'text', defaultHidden: true },
  { key: 'nexus_docs_upload', label: 'Nexus docs upload', group: 'Booking / Docs', headerBg: '#e0e7ff', headerFg: '#312e81', editable: true, type: 'text', defaultHidden: true },
  { key: 'fty_remark', label: 'FTY remark', group: 'Booking / Docs', headerBg: '#f3e8ff', headerFg: '#581c87', editable: true, type: 'text', defaultHidden: true },

  { key: 'po_number', label: 'PO Number', group: 'Order / Cargo', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text' },
  { key: 'factory_po_number', label: 'Factory PO Number (Khóa)', group: 'Order / Cargo', headerBg: '#fef08a', headerFg: '#713f12', cellBg: '#fefce8', editable: false, type: 'text' },
  { key: 'buyer_item_number', label: 'Buyer Item Number', group: 'Order / Cargo', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },
  { key: 'color_description', label: 'Color Description', group: 'Order / Cargo', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },
  { key: 'destination_country', label: 'Destination Country', group: 'Order / Cargo', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text' },
  { key: 'warehouse_code', label: 'Warehouse Code', group: 'Order / Cargo', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },
  { key: 'style_description', label: 'Style Description', group: 'Order / Cargo', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },
  { key: 'gender', label: 'Gender', group: 'Order / Cargo', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },
  { key: 'order_type', label: 'Order Type', group: 'Order / Cargo', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },
  { key: 'shipment_method', label: 'Shipment method', group: 'Order / Cargo', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text' },
  { key: 'equip_type', label: 'Equip type', group: 'Order / Cargo', headerBg: '#fce7f3', headerFg: '#831843', editable: true, type: 'text' },
  { key: 'fty_equip_remark', label: 'FTY Equipment remark', group: 'Order / Cargo', headerBg: '#f9a8d4', headerFg: '#500724', editable: true, type: 'text', defaultHidden: true },
  { key: 'new_swed', label: 'New SWED (Exgo)', group: 'Order / Cargo', headerBg: '#f9a8d4', headerFg: '#500724', editable: true, type: 'date', defaultHidden: true },
  { key: 'late_vb_reason', label: 'Late VB Reason', group: 'Order / Cargo', headerBg: '#f9a8d4', headerFg: '#500724', editable: true, type: 'text', defaultHidden: true },
  { key: 'quantity_prs', label: 'Quantity (prs)', group: 'Order / Cargo', headerBg: '#d1fae5', headerFg: '#065f46', editable: true, type: 'number', decimals: 0, align: 'right' },
  { key: 'ctns', label: 'CTNS', group: 'Order / Cargo', headerBg: '#d1fae5', headerFg: '#065f46', editable: true, type: 'number', decimals: 0, align: 'right' },
  { key: 'nw_kgs', label: 'N.W (kgs)', group: 'Order / Cargo', headerBg: '#d1fae5', headerFg: '#065f46', editable: true, type: 'number', decimals: 2, align: 'right' },
  { key: 'gw_kgs', label: 'G.W (kgs)', group: 'Order / Cargo', headerBg: '#d1fae5', headerFg: '#065f46', editable: true, type: 'number', decimals: 2, align: 'right' },
  { key: 'cbm', label: 'CBM', group: 'Order / Cargo', headerBg: '#d1fae5', headerFg: '#065f46', editable: true, type: 'number', decimals: 3, align: 'right' },

  { key: 'rtd', label: 'Requested ready date (RTD)', group: 'Schedule / Finance', headerBg: '#e0f2fe', headerFg: '#0c4a6e', editable: true, type: 'date', defaultHidden: true },
  { key: 'swed', label: 'Ship Window End Date', group: 'Schedule / Finance', headerBg: '#e0f2fe', headerFg: '#0c4a6e', editable: true, type: 'date' },
  { key: 'est_crd_in_vb', label: 'Est Cargo Ready date in VB', group: 'Schedule / Finance', headerBg: '#e0f2fe', headerFg: '#0c4a6e', editable: true, type: 'date', defaultHidden: true },
  { key: 'actual_ship_date', label: 'Actual Ship Date', group: 'Schedule / Finance', headerBg: '#e0f2fe', headerFg: '#0c4a6e', editable: true, type: 'date', defaultHidden: true },
  { key: 'unit_price_usd', label: 'Unit price (usd)', group: 'Schedule / Finance', headerBg: '#fef9c3', headerFg: '#713f12', editable: true, type: 'number', decimals: 2, align: 'right', defaultHidden: true },
  { key: 'total_fob_amount', label: 'Total FOB amount', group: 'Schedule / Finance', headerBg: '#fef08a', headerFg: '#713f12', cellBg: '#fefce8', type: 'number', decimals: 2, align: 'right', defaultHidden: true },
  { key: 'extra_cost_usd', label: 'Extra cost (usd)', group: 'Schedule / Finance', headerBg: '#fef9c3', headerFg: '#713f12', editable: true, type: 'number', decimals: 2, align: 'right', defaultHidden: true },
  { key: 'nexus_invoice_amount', label: 'Nexus invoice amount (usd)', group: 'Schedule / Finance', headerBg: '#fef08a', headerFg: '#713f12', cellBg: '#fefce8', type: 'number', decimals: 2, align: 'right', defaultHidden: true },
  { key: 'hts_code', label: 'HTS Code', group: 'Schedule / Finance', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },
  { key: 'po_category', label: 'PO Category', group: 'Schedule / Finance', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },
  { key: 'season', label: 'Season', group: 'Schedule / Finance', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },
  { key: 'vendor_name', label: 'Vendor name', group: 'Schedule / Finance', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },
  { key: 'buyer_name', label: 'Buyer Name', group: 'Schedule / Finance', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },
  { key: 'final_destination_nxs', label: 'Final Destination_Nxs', group: 'Schedule / Finance', headerBg: '#e2e8f0', headerFg: '#0f172a', editable: true, type: 'text', defaultHidden: true },

  { key: 'vessel_flight_no', label: 'Vessel or Flight no.', group: 'Vessel / Container', headerBg: '#ccfbf1', headerFg: '#134e4a', editable: true, type: 'text', defaultHidden: true },
  { key: 'vessel_etd', label: 'Vessel or Flight ETD', group: 'Vessel / Container', headerBg: '#ccfbf1', headerFg: '#134e4a', editable: true, type: 'date', defaultHidden: true },
  { key: 'vessel_atd', label: 'Vessel or Flight ATD', group: 'Vessel / Container', headerBg: '#ccfbf1', headerFg: '#134e4a', editable: true, type: 'date', defaultHidden: true },
  { key: 'container_no', label: 'Container No.', group: 'Vessel / Container', headerBg: '#ccfbf1', headerFg: '#134e4a', editable: true, type: 'text', defaultHidden: true },
  { key: 'seal_no', label: 'Seal No.', group: 'Vessel / Container', headerBg: '#ccfbf1', headerFg: '#134e4a', editable: true, type: 'text', defaultHidden: true },
  { key: 'place_of_delivery', label: 'Place of Delivery', group: 'Vessel / Container', headerBg: '#e0e7ff', headerFg: '#312e81', editable: true, type: 'text', defaultHidden: true },
  { key: 'final_destination', label: 'Final Destination', group: 'Vessel / Container', headerBg: '#e0e7ff', headerFg: '#312e81', editable: true, type: 'text', defaultHidden: true },
  { key: 'si_vgm_cutoff', type: 'datetime', label: 'SI/VGM cut-off', group: 'Vessel / Container', headerBg: '#fef3c7', headerFg: '#78350f', editable: true, defaultHidden: true },
  { key: 'place_of_cfs_cy', label: 'Place of CFS/CY drop off', group: 'Vessel / Container', headerBg: '#fef3c7', headerFg: '#78350f', editable: true, type: 'text', defaultHidden: true },
  { key: 'cfs_cy_cutoff', type: 'datetime', label: 'CFS/CY Cut-off', group: 'Vessel / Container', headerBg: '#fef3c7', headerFg: '#78350f', editable: true, defaultHidden: true },
  { key: 'exit_factory_datetime', type: 'datetime', label: 'Exit Factory date/time', group: 'Vessel / Container', headerBg: '#fef3c7', headerFg: '#78350f', editable: true, defaultHidden: true },
  { key: 'fi_di_schedule', label: 'FI/DI schedule', group: 'Vessel / Container', headerBg: '#f1f5f9', headerFg: '#334155', editable: true, type: 'text', defaultHidden: true },
  { key: 'actual_fi_date', label: 'Actual FI Date', group: 'Vessel / Container', headerBg: '#f1f5f9', headerFg: '#334155', editable: true, type: 'date', defaultHidden: true },
  { key: 'inspection_status', label: 'Inspection Status', group: 'Vessel / Container', headerBg: '#f1f5f9', headerFg: '#334155', editable: true, type: 'text', defaultHidden: true },
  { key: 'no_of_micro_pak', label: 'No. of Micro pak', group: 'Vessel / Container', headerBg: '#f1f5f9', headerFg: '#334155', editable: true, type: 'number', decimals: 0, align: 'right', defaultHidden: true },
];

const COLS_STORAGE_KEY = 'wsv_load_plan_custom_cols_v2';
const STATE_STORAGE_KEY = 'wsv_load_plan_persisted_state_v1';

interface PendingImportConfirm {
  fileName: string;
  rows: LoadPlanRow[];
  importedHeaders: ImportedHeaderInfo[];
  schemaCheck: LoadPlanSchemaCheck;
}

function buildColumnsFromImportedHeaders(importedHeaders: ImportedHeaderInfo[]): ColDef[] {
  const baseByKey = new Map<keyof LoadPlanRow, ColDef>();
  for (const c of BASE_COLS) {
    baseByKey.set(c.key, c);
  }

  const ordered: ColDef[] = [];
  const usedKeys = new Set<keyof LoadPlanRow>();

  for (const h of importedHeaders) {
    if (!h.rawHeader) continue;
    if (h.mappedField && baseByKey.has(h.mappedField)) {
      const base = baseByKey.get(h.mappedField)!;
      ordered.push({
        ...base,
        label: h.rawHeader,
      });
      usedKeys.add(h.mappedField);
    }
  }

  // Giữ các cột còn lại của BASE_COLS nếu file import không có (hoặc ẩn đi nếu cần)
  for (const base of BASE_COLS) {
    if (!usedKeys.has(base.key)) {
      ordered.push({
        ...base,
        defaultHidden: true,
      });
    }
  }

  return ordered.length > 0 ? ordered : BASE_COLS;
}

export default function LoadPlanPage() {
  const fileRef = useRef<HTMLInputElement>(null);
  const [rows, setRows] = useState<LoadPlanRow[]>([]);
  const [columns, setColumns] = useState<ColDef[]>(BASE_COLS);
  const [baselineHeaders, setBaselineHeaders] = useState<ImportedHeaderInfo[] | null>(null);
  const [hydrated, setHydrated] = useState(false);

  const [search, setSearch] = useState('');
  const [statusFilter, setStatusFilter] = useState('ALL');
  const [monthFilter, setMonthFilter] = useState('ALL');
  const [equipFilter, setEquipFilter] = useState('ALL');
  const [countryFilter, setCountryFilter] = useState('ALL');
  const [onlySelectedPo, setOnlySelectedPo] = useState(false);
  const [pastedPoSet, setPastedPoSet] = useState<Set<string>>(new Set());
  const [showPasteModal, setShowPasteModal] = useState(false);
  const [pasteText, setPasteText] = useState('');
  const [showColModal, setShowColModal] = useState(false);

  const [pendingConfirm, setPendingConfirm] = useState<PendingImportConfirm | null>(null);

  const [hiddenCols, setHiddenCols] = useState<Set<string>>(() => {
    const def = new Set<string>();
    for (const c of BASE_COLS) if (c.defaultHidden) def.add(c.key);
    return def;
  });

  // Khôi phục toàn bộ dữ liệu Load Plan, thứ tự cột/header và cấu hình ẩn/hiện cột khi reload trang
  useEffect(() => {
    try {
      const savedStateRaw = localStorage.getItem(STATE_STORAGE_KEY);
      if (savedStateRaw) {
        const parsed = JSON.parse(savedStateRaw);
        if (Array.isArray(parsed.rows)) setRows(parsed.rows);
        if (Array.isArray(parsed.columns) && parsed.columns.length > 0) setColumns(parsed.columns);
        if (Array.isArray(parsed.baselineHeaders)) setBaselineHeaders(parsed.baselineHeaders);
        if (typeof parsed.search === 'string') setSearch(parsed.search);
        if (typeof parsed.statusFilter === 'string') setStatusFilter(parsed.statusFilter);
        if (typeof parsed.monthFilter === 'string') setMonthFilter(parsed.monthFilter);
        if (typeof parsed.equipFilter === 'string') setEquipFilter(parsed.equipFilter);
        if (typeof parsed.countryFilter === 'string') setCountryFilter(parsed.countryFilter);
        if (typeof parsed.onlySelectedPo === 'boolean') setOnlySelectedPo(parsed.onlySelectedPo);
        if (Array.isArray(parsed.pastedPoList)) setPastedPoSet(new Set(parsed.pastedPoList));
      }

      const savedColsRaw = localStorage.getItem(COLS_STORAGE_KEY);
      if (savedColsRaw) {
        const arr = JSON.parse(savedColsRaw);
        if (Array.isArray(arr)) setHiddenCols(new Set(arr));
      }
    } catch {
      // ignore storage errors
    } finally {
      setHydrated(true);
    }
  }, []);

  // Tự động lưu dữ liệu Load Plan & cấu trúc cột mỗi khi thay đổi
  useEffect(() => {
    if (!hydrated) return;
    try {
      localStorage.setItem(
        STATE_STORAGE_KEY,
        JSON.stringify({
          rows,
          columns,
          baselineHeaders,
          search,
          statusFilter,
          monthFilter,
          equipFilter,
          countryFilter,
          onlySelectedPo,
          pastedPoList: Array.from(pastedPoSet),
        })
      );
    } catch {
      // ignore quota/storage errors
    }
  }, [
    hydrated,
    rows,
    columns,
    baselineHeaders,
    search,
    statusFilter,
    monthFilter,
    equipFilter,
    countryFilter,
    onlySelectedPo,
    pastedPoSet,
  ]);

  const saveHiddenCols = (next: Set<string>) => {
    setHiddenCols(next);
    try {
      localStorage.setItem(COLS_STORAGE_KEY, JSON.stringify(Array.from(next)));
    } catch {
      // ignore storage errors
    }
  };

  const [editingCell, setEditingCell] = useState<{ rowIdx: number; key: EditableField } | null>(null);
  const [draftVal, setDraftVal] = useState('');
  const [message, setMessage] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);
  const [loading, setLoading] = useState(false);

  const commitImportedData = (
    fileName: string,
    parsedRows: LoadPlanRow[],
    importedHeaders: ImportedHeaderInfo[]
  ) => {
    const nextCols = buildColumnsFromImportedHeaders(importedHeaders);
    setRows(parsedRows);
    setColumns(nextCols);
    setBaselineHeaders(importedHeaders);
    setPastedPoSet(new Set());
    setOnlySelectedPo(false);

    // Tự động hiện các cột có trong file import (trừ khi đã ẩn thủ công trước đó)
    const visibleKeys = new Set(
      nextCols.filter((c) => c.mappedField !== undefined).map((c) => c.key)
    );
    const importedFieldKeys = new Set(
      importedHeaders.map((h) => h.mappedField).filter((k): k is keyof LoadPlanRow => Boolean(k))
    );
    setHiddenCols((prev) => {
      const updated = new Set(prev);
      for (const k of importedFieldKeys) {
        updated.delete(k);
      }
      void visibleKeys;
      try {
        localStorage.setItem(COLS_STORAGE_KEY, JSON.stringify(Array.from(updated)));
      } catch {
        // ignore
      }
      return updated;
    });

    setMessage({
      type: 'ok',
      text: `Đã import ${parsedRows.length} PO từ "${fileName}" theo đúng cấu trúc cột của file.`,
    });
  };

  const handleImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    setMessage(null);
    try {
      const result = await parseFinalLoadPlanWithSchema(file, baselineHeaders);
      if (result.rows.length === 0) {
        setMessage({ type: 'err', text: 'Không tìm thấy dòng PO hợp lệ trong file Load Plan.' });
      } else if (result.schemaCheck.hasChanges) {
        setPendingConfirm({
          fileName: file.name,
          rows: result.rows,
          importedHeaders: result.importedHeaders,
          schemaCheck: result.schemaCheck,
        });
      } else {
        commitImportedData(file.name, result.rows, result.importedHeaders);
      }
    } catch (err) {
      setMessage({ type: 'err', text: err instanceof Error ? err.message : 'Lỗi đọc file Load Plan.' });
    } finally {
      setLoading(false);
      e.target.value = '';
    }
  };

  const applyPastePoList = () => {
    const tokens = pasteText
      .split(/[\s,;\t\r\n]+/)
      .map((s) => s.trim().toUpperCase())
      .filter(Boolean);
    const set = new Set(tokens);
    setPastedPoSet(set);
    setOnlySelectedPo(set.size > 0);
    setShowPasteModal(false);
    setMessage({
      type: 'ok',
      text: set.size > 0
        ? `Đã áp dụng danh sách ${set.size} mã PO. Đang lọc theo danh sách PO đã dán.`
        : 'Đã xóa bộ lọc Paste PO list.',
    });
  };

  const commitEdit = (rowIdx: number, key: EditableField, raw: string) => {
    setRows((prev) => {
      const next = [...prev];
      const cur = { ...next[rowIdx] };
      const colMeta = columns.find((c) => c.key === key);

      if (colMeta?.type === 'number') {
        const cleaned = raw.replace(/,/g, '').trim();
        const num = cleaned === '' ? 0 : Number(cleaned);
        if (!Number.isFinite(num)) return prev;
        if (key === 'nw_kgs' || key === 'gw_kgs') {
          (cur[key] as number) = Math.round(num * 100) / 100;
        } else if (key === 'cbm') {
          (cur[key] as number) = Math.round(num * 1000) / 1000;
        } else if (key === 'quantity_prs' || key === 'ctns' || key === 'no_of_micro_pak') {
          (cur[key] as number) = Math.round(num);
        } else {
          (cur[key] as number) = Math.round(num * 100) / 100;
        }
      } else {
        const trimmed = raw.trim();
        (cur[key] as string | null) = trimmed === '' ? null : trimmed;
      }

      if (key === 'swed') {
        cur.swed_month = calcSwedMonth(cur.swed);
        cur.deadline_booking = calcDeadlineBooking(cur.swed);
        cur.vb_status_warning = calcVbWarning(cur.deadline_booking, cur.vendor_booking_no);
      }
      if (key === 'vendor_booking_no') {
        cur.vb_status_warning = calcVbWarning(cur.deadline_booking, cur.vendor_booking_no);
      }
      const fob = Math.round((cur.quantity_prs ?? 0) * (cur.unit_price_usd ?? 0) * 100) / 100;
      const extra = cur.extra_cost_usd ?? 0;
      cur.total_fob_amount = fob;
      cur.nexus_invoice_amount = Math.round((fob + extra) * 100) / 100;

      next[rowIdx] = cur;
      return next;
    });
    setEditingCell(null);
  };

  const months = useMemo(
    () => Array.from(new Set(rows.map((r) => r.swed_month).filter(Boolean) as string[])).sort(),
    [rows]
  );
  const statuses = useMemo(
    () => Array.from(new Set(rows.map((r) => r.shipment_status).filter(Boolean) as string[])).sort(),
    [rows]
  );
  const equips = useMemo(
    () => Array.from(new Set(rows.map((r) => r.equip_type).filter(Boolean) as string[])).sort(),
    [rows]
  );
  const countries = useMemo(
    () => Array.from(new Set(rows.map((r) => r.destination_country).filter(Boolean) as string[])).sort(),
    [rows]
  );

  const filteredWithIndex = useMemo(() => {
    const q = search.trim().toLowerCase();
    return rows
      .map((row, originalIndex) => ({ row, originalIndex }))
      .filter(({ row: r }) => {
        if (onlySelectedPo && pastedPoSet.size > 0) {
          const fpo = r.factory_po_number.toUpperCase();
          const cpo = (r.po_number ?? '').toUpperCase();
          if (!pastedPoSet.has(fpo) && !pastedPoSet.has(cpo)) return false;
        }
        if (monthFilter !== 'ALL' && r.swed_month !== monthFilter) return false;
        if (statusFilter !== 'ALL' && r.shipment_status !== statusFilter) return false;
        if (equipFilter !== 'ALL' && r.equip_type !== equipFilter) return false;
        if (countryFilter !== 'ALL' && r.destination_country !== countryFilter) return false;
        if (!q) return true;
        return (
          r.factory_po_number.toLowerCase().includes(q) ||
          (r.po_number ?? '').toLowerCase().includes(q) ||
          (r.invoice_number ?? '').toLowerCase().includes(q) ||
          (r.destination_country ?? '').toLowerCase().includes(q) ||
          (r.forwarder_name ?? '').toLowerCase().includes(q) ||
          (r.equip_type ?? '').toLowerCase().includes(q) ||
          (r.container_no ?? '').toLowerCase().includes(q)
        );
      });
  }, [rows, search, monthFilter, statusFilter, equipFilter, countryFilter, onlySelectedPo, pastedPoSet]);

  const filteredRows = useMemo(() => filteredWithIndex.map((x) => x.row), [filteredWithIndex]);

  const visibleCols = useMemo(
    () => columns.filter((c) => !hiddenCols.has(c.key)),
    [columns, hiddenCols]
  );

  // Chiều rộng cột = chiều dài dữ liệu dài nhất + 15pt (~20px); tiêu đề dài sẽ tự xuống dòng
  const colWidthsPx = useMemo(() => {
    const map: Record<string, number> = {};
    for (const col of visibleCols) {
      let maxDataLen = 0;
      for (const r of rows) {
        const raw = r[col.key];
        let disp = '';
        if (col.type === 'datetime') disp = formatDateTimeDisplay(raw as string | null);
        else if (col.type === 'date') disp = formatDateDisplay(raw as string | null);
        else if (col.type === 'number' && typeof raw === 'number') {
          disp = col.decimals === 0 ? raw.toLocaleString() : raw.toFixed(col.decimals ?? 2);
        } else {
          disp = raw === null || raw === undefined ? '' : String(raw);
        }
        if (disp.length > maxDataLen) maxDataLen = disp.length;
      }
      const dataWidth = Math.round(maxDataLen * 7 + 20);
      map[col.key] = Math.max(64, Math.min(dataWidth, 260));
    }
    return map;
  }, [visibleCols, rows]);

  const totals = useMemo(() => {
    let prs = 0, ctns = 0, nw = 0, gw = 0, cbm = 0, fob = 0;
    for (const r of filteredRows) {
      prs += r.quantity_prs ?? 0;
      ctns += r.ctns ?? 0;
      nw += r.nw_kgs ?? 0;
      gw += r.gw_kgs ?? 0;
      cbm += r.cbm ?? 0;
      fob += r.total_fob_amount ?? 0;
    }
    return { prs, ctns, nw, gw, cbm, fob };
  }, [filteredRows]);

  const resetAllFilters = () => {
    setSearch('');
    setMonthFilter('ALL');
    setStatusFilter('ALL');
    setEquipFilter('ALL');
    setCountryFilter('ALL');
    setOnlySelectedPo(false);
    setPastedPoSet(new Set());
  };

  const renderCellValue = (r: LoadPlanRow, col: ColDef) => {
    const v = r[col.key];
    if (col.key === 'vb_status_warning') {
      const w = String(v ?? '');
      const cls =
        w === 'BOOKED' ? 'bg-emerald-100 text-emerald-800'
        : w === 'OVERDUE' ? 'bg-red-100 text-red-800'
        : w === 'URGENT' ? 'bg-amber-100 text-amber-900'
        : w === 'WARNING' ? 'bg-yellow-100 text-yellow-900'
        : 'bg-slate-100 text-slate-600';
      return w ? <span className={`px-1.5 py-0.5 rounded text-[10px] font-semibold ${cls}`}>{w}</span> : '';
    }
    if (col.type === 'datetime') return formatDateTimeDisplay(v as string | null);
    if (col.type === 'date') return formatDateDisplay(v as string | null);
    if (col.type === 'number') {
      const n = v as number | null;
      if (n === null || n === undefined) return '';
      if (col.decimals === 0) return n.toLocaleString();
      if (col.decimals === 2) return n.toFixed(2);
      if (col.decimals === 3) return n.toFixed(3);
      return String(n);
    }
    return v === null || v === undefined ? '' : String(v);
  };

  const groups: ColDef['group'][] = ['Booking / Docs', 'Order / Cargo', 'Schedule / Finance', 'Vessel / Container'];

  return (
    <div className="p-4 md:p-5 space-y-3.5">
      {/* Header & Action Buttons */}
      <div className="flex flex-wrap items-center justify-between gap-2.5">
        <div>
          <h1 className="text-xl font-bold text-slate-900">3. Load Plan &amp; Reports</h1>
          <p className="text-xs text-slate-500">
            Cột động theo file import · Tự lưu khi reload · Click đúp sửa mọi ô (trừ <b>Factory PO</b>) · Độ rộng = dữ liệu dài nhất + 15pt.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <input ref={fileRef} type="file" accept=".xlsx,.xlsm" className="hidden" onChange={handleImport} />
          <button
            onClick={() => fileRef.current?.click()}
            disabled={loading}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-medium shadow-sm disabled:opacity-50"
          >
            <Upload className="w-3.5 h-3.5" />
            {loading ? 'Đang đọc...' : 'Import Load Plan'}
          </button>

          <button
            onClick={() => setShowPasteModal(true)}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium border shadow-sm ${
              onlySelectedPo && pastedPoSet.size > 0
                ? 'bg-amber-500 text-white border-amber-600'
                : 'bg-white hover:bg-slate-50 text-slate-800 border-slate-300'
            }`}
          >
            <ClipboardPaste className="w-3.5 h-3.5" />
            Paste PO list {pastedPoSet.size > 0 ? `(${pastedPoSet.size})` : ''}
          </button>

          <button
            onClick={() => setShowColModal(true)}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white hover:bg-slate-50 text-slate-800 border border-slate-300 text-xs font-medium shadow-sm"
          >
            <Columns3 className="w-3.5 h-3.5" />
            Ẩn/Hiện cột ({visibleCols.length}/{columns.length})
          </button>

          <button
            disabled={filteredRows.length === 0}
            onClick={() => exportFinalLoadPlan(filteredRows)}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-medium shadow-sm disabled:opacity-40"
          >
            <Download className="w-3.5 h-3.5" />
            1. Load Plan
          </button>

          <button
            disabled={filteredRows.length === 0}
            onClick={() => exportShipmentReport(filteredRows)}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-medium shadow-sm disabled:opacity-40"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            2. Report
          </button>

          <button
            disabled={filteredRows.length === 0}
            onClick={() => exportShipmentSchedule(filteredRows)}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-sky-600 hover:bg-sky-700 text-white text-xs font-medium shadow-sm disabled:opacity-40"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            3. Schedule
          </button>

          <button
            disabled={filteredRows.length === 0}
            onClick={() => exportWeeklyLoadingPlan(filteredRows)}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-900 text-white text-xs font-medium shadow-sm disabled:opacity-40"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            4. Weekly Plan
          </button>
        </div>
      </div>

      {message && (
        <div
          className={`flex items-center justify-between gap-2 px-3 py-2 rounded-lg text-xs border ${
            message.type === 'ok'
              ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
              : 'bg-red-50 border-red-200 text-red-800'
          }`}
        >
          <div className="flex items-center gap-2">
            {message.type === 'ok' ? <CheckCircle2 className="w-4 h-4 shrink-0" /> : <AlertTriangle className="w-4 h-4 shrink-0" />}
            <span>{message.text}</span>
          </div>
          <button onClick={() => setMessage(null)} className="text-current opacity-60 hover:opacity-100">
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Filter Bar */}
      <div className="flex flex-wrap items-center gap-2 bg-white p-2.5 rounded-xl border border-slate-200 shadow-sm">
        <div className="flex items-center gap-1 text-xs font-semibold text-slate-600 px-1">
          <Filter className="w-3.5 h-3.5" />
          Lọc:
        </div>

        <div className="relative flex-1 min-w-[200px]">
          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
          <input
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Tìm Factory PO, PO, Invoice, Country, LSP, Equip, Cont..."
            className="w-full pl-8 pr-2.5 py-1 text-xs border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500"
          />
        </div>

        <select
          value={monthFilter}
          onChange={(e) => setMonthFilter(e.target.value)}
          className="px-2 py-1 text-xs border border-slate-200 rounded-lg bg-white"
        >
          <option value="ALL">SWED Month: Tất cả</option>
          {months.map((m) => <option key={m} value={m}>{m}</option>)}
        </select>

        <select
          value={statusFilter}
          onChange={(e) => setStatusFilter(e.target.value)}
          className="px-2 py-1 text-xs border border-slate-200 rounded-lg bg-white"
        >
          <option value="ALL">Status: Tất cả</option>
          {statuses.map((s) => <option key={s} value={s}>{s}</option>)}
        </select>

        <select
          value={equipFilter}
          onChange={(e) => setEquipFilter(e.target.value)}
          className="px-2 py-1 text-xs border border-slate-200 rounded-lg bg-white"
        >
          <option value="ALL">Equip: Tất cả</option>
          {equips.map((eq) => <option key={eq} value={eq}>{eq}</option>)}
        </select>

        <select
          value={countryFilter}
          onChange={(e) => setCountryFilter(e.target.value)}
          className="px-2 py-1 text-xs border border-slate-200 rounded-lg bg-white"
        >
          <option value="ALL">Country: Tất cả</option>
          {countries.map((c) => <option key={c} value={c}>{c}</option>)}
        </select>

        {pastedPoSet.size > 0 && (
          <label className="inline-flex items-center gap-1 px-2 py-1 rounded-lg bg-amber-50 border border-amber-200 text-amber-900 text-xs cursor-pointer">
            <input
              type="checkbox"
              checked={onlySelectedPo}
              onChange={(e) => setOnlySelectedPo(e.target.checked)}
            />
            Chỉ PO đã dán ({pastedPoSet.size})
          </label>
        )}

        <button
          onClick={resetAllFilters}
          title="Xóa toàn bộ lọc"
          className="inline-flex items-center gap-1 px-2 py-1 rounded-lg border border-slate-200 hover:bg-slate-50 text-xs text-slate-600"
        >
          <RotateCcw className="w-3 h-3" />
          Reset lọc
        </button>
      </div>

      {/* Summary Totals Strip */}
      <div className="flex flex-wrap items-center justify-between gap-2 bg-slate-100/80 px-3 py-1.5 rounded-lg border border-slate-200 text-[11px] text-slate-700">
        <div className="flex flex-wrap items-center gap-3">
          <span>Hiển thị: <b>{filteredRows.length}</b> / {rows.length} PO</span>
          <span>PRS: <b>{totals.prs.toLocaleString()}</b></span>
          <span>CTNS: <b>{totals.ctns.toLocaleString()}</b></span>
          <span>N.W: <b>{totals.nw.toFixed(2)}</b></span>
          <span>G.W: <b>{totals.gw.toFixed(2)}</b></span>
          <span>CBM: <b>{totals.cbm.toFixed(3)}</b></span>
          <span>FOB: <b>{totals.fob.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</b></span>
        </div>
        <span className="text-[10px] text-slate-500">
          Ô vàng <b>Factory PO Number</b> khóa không sửa · Nhấn <b>Enter</b> để lưu ô đang sửa
        </span>
      </div>

      {/* Main Load Plan Table */}
      <div className="bg-white rounded-xl border border-slate-300 shadow-sm overflow-auto max-h-[66vh]">
        <table className="w-full text-[11px] border-collapse">
          <thead className="sticky top-0 z-10">
            <tr>
              {visibleCols.map((col) => {
                const w = colWidthsPx[col.key] ?? 96;
                return (
                  <th
                    key={col.key}
                    style={{
                      backgroundColor: col.headerBg,
                      color: col.headerFg,
                      width: `${w}px`,
                      minWidth: `${w}px`,
                      maxWidth: `${w}px`,
                    }}
                    className="px-2 py-1.5 text-left font-semibold whitespace-normal break-words leading-tight align-bottom border-b border-r border-slate-300 select-none"
                  >
                    {col.label}
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody>
            {filteredWithIndex.length === 0 ? (
              <tr>
                <td colSpan={Math.max(visibleCols.length, 1)} className="px-4 py-12 text-center text-slate-400">
                  Chưa có dữ liệu. Bấm <b>Import Load Plan</b> để nạp file mẫu vào.
                </td>
              </tr>
            ) : (
              filteredWithIndex.map(({ row: r, originalIndex }) => (
                <tr key={`${r.factory_po_number}-${originalIndex}`} className="hover:brightness-[0.98]">
                  {visibleCols.map((col) => {
                    const isLockedFpo = col.key === 'factory_po_number';
                    const isEditing =
                      editingCell?.rowIdx === originalIndex && editingCell?.key === col.key;
                    const bg = isEditing
                      ? '#ffffff'
                      : col.cellBg ?? '#ffffff';

                    return (
                      <td
                        key={col.key}
                        style={{
                          backgroundColor: bg,
                          width: `${colWidthsPx[col.key] ?? 96}px`,
                          minWidth: `${colWidthsPx[col.key] ?? 96}px`,
                          maxWidth: `${colWidthsPx[col.key] ?? 96}px`,
                        }}
                        onDoubleClick={() => {
                          if (!col.editable || isLockedFpo) return;
                          const curVal = r[col.key];
                          setEditingCell({ rowIdx: originalIndex, key: col.key as EditableField });
                          setDraftVal(curVal === null || curVal === undefined ? '' : String(curVal));
                        }}
                        title={
                          isLockedFpo
                            ? 'Factory PO Number là khóa chính — không cho phép chỉnh sửa'
                            : col.editable
                            ? 'Click đúp để chỉnh sửa'
                            : 'Trường tự động tính toán'
                        }
                        className={`px-2 py-1.5 whitespace-nowrap border-b border-r border-slate-200 ${
                          col.align === 'right' ? 'text-right tabular-nums' : 'text-left'
                        } ${isLockedFpo ? 'font-semibold text-amber-950 cursor-not-allowed' : col.editable ? 'cursor-cell' : 'text-slate-700'}`}
                      >
                        {isEditing ? (
                          <input
                            autoFocus
                            value={draftVal}
                            onChange={(e) => setDraftVal(e.target.value)}
                            onBlur={() => commitEdit(originalIndex, col.key as EditableField, draftVal)}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') {
                                commitEdit(originalIndex, col.key as EditableField, draftVal);
                              } else if (e.key === 'Escape') {
                                setEditingCell(null);
                              }
                            }}
                            className="w-full min-w-[90px] px-1 py-0.5 text-[11px] bg-white text-slate-900 border border-blue-500 rounded focus:outline-none"
                          />
                        ) : (
                          renderCellValue(r, col)
                        )}
                      </td>
                    );
                  })}
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>

      {/* Modal Xác nhận khi file import có xáo trộn cột / thêm bớt cột / đổi tên header */}
      {pendingConfirm && (
        <div className="fixed inset-0 z-50 bg-black/45 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl border border-amber-300 shadow-xl w-full max-w-xl p-4 space-y-3">
            <div className="flex items-center justify-between">
              <div className="flex items-center gap-2 text-amber-800">
                <AlertTriangle className="w-4 h-4 shrink-0" />
                <h2 className="text-sm font-bold">Phát hiện thay đổi cấu trúc cột trong file import</h2>
              </div>
              <button onClick={() => setPendingConfirm(null)} className="text-slate-400 hover:text-slate-700">
                <X className="w-4 h-4" />
              </button>
            </div>

            <p className="text-xs text-slate-600">
              File <b>{pendingConfirm.fileName}</b> có thay đổi so với cấu trúc cột hiện tại:
            </p>

            <ul className="list-disc pl-5 space-y-1 text-xs text-slate-800 bg-amber-50/70 p-3 rounded-lg border border-amber-200">
              {pendingConfirm.schemaCheck.summaryLines.map((line, i) => (
                <li key={i}>{line}</li>
              ))}
            </ul>

            <p className="text-[11px] text-slate-500">
              Anh có muốn áp dụng thứ tự cột, header và dữ liệu mới từ file này không?
            </p>

            <div className="flex items-center justify-end gap-2 pt-1">
              <button
                onClick={() => setPendingConfirm(null)}
                className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg hover:bg-slate-50"
              >
                Hủy import
              </button>
              <button
                onClick={() => {
                  const item = pendingConfirm;
                  setPendingConfirm(null);
                  commitImportedData(item.fileName, item.rows, item.importedHeaders);
                }}
                className="px-3.5 py-1.5 text-xs font-medium bg-blue-600 hover:bg-blue-700 text-white rounded-lg"
              >
                Xác nhận áp dụng cấu trúc mới
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Paste PO List */}
      {showPasteModal && (
        <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-lg p-4 space-y-3">
            <div className="flex items-center justify-between">
              <h2 className="text-sm font-bold text-slate-900">Paste PO List (Factory PO hoặc Customer PO)</h2>
              <button onClick={() => setShowPasteModal(false)} className="text-slate-400 hover:text-slate-700">
                <X className="w-4 h-4" />
              </button>
            </div>
            <p className="text-xs text-slate-500">
              Dán danh sách mã PO (mỗi mã một dòng, hoặc cách nhau bởi dấu phẩy, dấu cách, tab):
            </p>
            <textarea
              rows={7}
              value={pasteText}
              onChange={(e) => setPasteText(e.target.value)}
              placeholder={'WSV26050006\nWSV26050009A\nPO380059865'}
              className="w-full p-2.5 text-xs font-mono border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500"
            />
            <div className="flex items-center justify-between pt-1">
              <button
                onClick={() => {
                  setPasteText('');
                  setPastedPoSet(new Set());
                  setOnlySelectedPo(false);
                  setShowPasteModal(false);
                }}
                className="px-3 py-1.5 text-xs text-slate-600 hover:bg-slate-100 rounded-lg"
              >
                Xóa danh sách PO
              </button>
              <div className="flex items-center gap-2">
                <button
                  onClick={() => setShowPasteModal(false)}
                  className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg hover:bg-slate-50"
                >
                  Hủy
                </button>
                <button
                  onClick={applyPastePoList}
                  className="px-3.5 py-1.5 text-xs font-medium bg-blue-600 hover:bg-blue-700 text-white rounded-lg"
                >
                  Áp dụng lọc PO
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Modal Custom Ẩn/Hiện Cột */}
      {showColModal && (
        <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-3xl max-h-[85vh] flex flex-col">
            <div className="flex items-center justify-between px-4 py-3 border-b border-slate-200">
              <div>
                <h2 className="text-sm font-bold text-slate-900">Tùy biến Ẩn / Hiện Cột (Custom Columns)</h2>
                <p className="text-[11px] text-slate-500">
                  Tự động lưu cấu hình cột của anh trên trình duyệt này.
                </p>
              </div>
              <button onClick={() => setShowColModal(false)} className="text-slate-400 hover:text-slate-700">
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-4 overflow-y-auto space-y-4">
              <div className="flex flex-wrap items-center gap-2 text-xs">
                <button
                  onClick={() => saveHiddenCols(new Set())}
                  className="px-2.5 py-1 rounded-lg bg-blue-50 text-blue-700 border border-blue-200 font-medium"
                >
                  Hiện tất cả ({columns.length})
                </button>
                <button
                  onClick={() => {
                    const def = new Set<string>();
                    for (const c of columns) if (c.defaultHidden) def.add(c.key);
                    saveHiddenCols(def);
                  }}
                  className="px-2.5 py-1 rounded-lg bg-slate-100 text-slate-700 border border-slate-200 font-medium"
                >
                  Mặc định gọn
                </button>
              </div>

              {groups.map((grp) => {
                const colsInGrp = columns.filter((c) => c.group === grp);
                return (
                  <div key={grp} className="space-y-1.5">
                    <div className="text-xs font-bold text-slate-700 border-b border-slate-100 pb-1">
                      {grp}
                    </div>
                    <div className="grid grid-cols-2 sm:grid-cols-3 gap-1.5">
                      {colsInGrp.map((c) => {
                        const checked = !hiddenCols.has(c.key);
                        return (
                          <label
                            key={c.key}
                            className="flex items-center gap-2 px-2 py-1 rounded border border-slate-100 hover:bg-slate-50 text-[11px] cursor-pointer"
                          >
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() => {
                                const next = new Set(hiddenCols);
                                if (checked) next.add(c.key);
                                else next.delete(c.key);
                                saveHiddenCols(next);
                              }}
                            />
                            <span className="truncate" title={c.label}>{c.label}</span>
                          </label>
                        );
                      })}
                    </div>
                  </div>
                );
              })}
            </div>

            <div className="flex items-center justify-end px-4 py-3 border-t border-slate-200">
              <button
                onClick={() => setShowColModal(false)}
                className="px-4 py-1.5 text-xs font-medium bg-blue-600 hover:bg-blue-700 text-white rounded-lg"
              >
                Xong
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
