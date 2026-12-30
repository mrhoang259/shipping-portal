'use client';
import * as XLSX from 'xlsx';

import { verifyAndConsumeSeals } from '@/lib/sealVerification';
import { useAuth } from '@/components/AuthProvider';
import LoadPlanDeadlineAlert from '@/components/LoadPlanDeadlineAlert';
import { useLanguage } from '@/components/LanguageProvider';
import DateTime24Picker from '@/components/DateTime24Picker';
import { supabase } from '@/lib/supabase';
import CreateLoadPlanModal from '@/components/CreateLoadPlanModal';
import { exportGeneratedLoadPlanExcel, type GeneratedLoadPlanRow } from '@/lib/loadPlanGenerator';
import { logLoadPlanAudit } from '@/lib/auditLogger';

import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  LoadPlanRow,
  ImportedHeaderInfo,
  LoadPlanSchemaCheck,
  parseFinalLoadPlanWithSchema,
  calcSwedMonth,
  calcDeadlineBooking,
  calcVbWarning,
  formatDateDisplay,
  formatDateTimeDisplay,
  exportFinalLoadPlan,
  exportShipmentReport,
  exportWeeklyLoadPlan,
  exportShipmentSchedule,
  exportWeeklyLoadingPlan,
} from '@/lib/loadPlanExcel';
import { syncInvoicesToShippingSummary } from '@/lib/shippingSummarySync';
import SyncModal, { type SyncModalProps } from '@/components/SyncModal';
import SyncOverdueBanner, { OverdueSyncItem } from '@/components/SyncOverdueBanner';

interface ColumnDef {
  key: keyof LoadPlanRow;
  label: string;
  group: 'invoice' | 'core' | 'qty' | 'date' | 'finance' | 'vessel';
  align?: 'left' | 'center' | 'right';
  editable?: boolean;
  lockedKey?: boolean;
  type?: 'text' | 'number' | 'date' | 'datetime';
  decimals?: number;
}

const SHIPMENT_STATUS_OPTIONS = ['SHIPPED', 'GOT BC', 'WAIT BC', 'WAIT APPROVAL', 'CHECKING'];
const COLUMNS: ColumnDef[] = [
  { key: 'swed_month', label: 'SWED month', group: 'invoice', align: 'center', editable: false },
  { key: 'invoice_no', label: 'Invoice number', group: 'invoice', align: 'center', editable: true },
  { key: 'invoice_date', label: 'Invoice date', group: 'invoice', align: 'center', editable: true, type: 'date' },
  { key: 'nexus_invoice_status', label: 'Nexus Invoice status', group: 'invoice', align: 'center', editable: true },
  { key: 'pp_number', label: 'Packing Plan Number (PP#)', group: 'core', align: 'center', editable: true },
  { key: 'deadline_booking', label: 'Deadline booking', group: 'invoice', align: 'center', editable: false, type: 'date' },
  { key: 'vb_status_warning', label: 'VB status warning', group: 'invoice', align: 'center', editable: false },
  { key: 'vendor_booking_no', label: 'Vendor Booking No. (PTS#)', group: 'invoice', align: 'center', editable: true },
  { key: 'pts_status', label: 'PTS status', group: 'invoice', align: 'center', editable: true },
  { key: 'pts_created_date', label: 'PTS Created date', group: 'invoice', align: 'center', editable: true, type: 'date' },
  { key: 'nexus_booking_tp', label: 'Nexus booking (TP#)', group: 'invoice', align: 'center', editable: true },
  { key: 'forwarder_name', label: 'Forwarder name (LSP)', group: 'invoice', align: 'center', editable: true },
  { key: 'forwarder_booking_no', label: 'Forwarder booking#', group: 'invoice', align: 'center', editable: true },
  { key: 'fwd_booking_received_date', label: 'FWD booking received date', group: 'invoice', align: 'center', editable: true, type: 'date' },
  { key: 'forwarder_bl_no', label: 'Forwarder B/L#', group: 'invoice', align: 'center', editable: true },
  { key: 'cutoff_time', label: "Cut off time (LSP's booking)", group: 'invoice', align: 'center', editable: true, type: 'date' },
  { key: 'shipment_status', label: 'Shipment status', group: 'invoice', align: 'center', editable: true },
  { key: 'nexus_pl_no', label: 'Nexus packing list no.', group: 'invoice', align: 'center', editable: true },
  { key: 'document_folder_no', label: 'Document Folder No.', group: 'invoice', align: 'center', editable: true },
  { key: 'nexus_docs_upload', label: 'Nexus docs upload', group: 'invoice', align: 'center', editable: true },
  { key: 'fty_remark', label: 'FTY remark', group: 'invoice', align: 'center', editable: true },

  { key: 'po_number', label: 'PO Number', group: 'core', align: 'center', editable: true },
  { key: 'factory_po_number', label: 'Factory PO Number', group: 'core', align: 'center', editable: false, lockedKey: true },
  { key: 'buyer_item_number', label: 'Buyer Item Number', group: 'core', align: 'center', editable: true },
  { key: 'color_description', label: 'Color Description', group: 'core', align: 'center', editable: true },
  { key: 'destination_country', label: 'Destination Country', group: 'core', align: 'center', editable: true },
  { key: 'warehouse_code', label: 'Warehouse Code', group: 'core', align: 'center', editable: true },
  { key: 'style_description', label: 'Style Description', group: 'core', align: 'center', editable: true },
  { key: 'gender', label: 'Gender', group: 'core', align: 'center', editable: true },
  { key: 'order_type', label: 'Order Type', group: 'core', align: 'center', editable: true },
  { key: 'shipment_method', label: 'Shipment method', group: 'core', align: 'center', editable: true },
  { key: 'equip_type', label: 'Equip type', group: 'core', align: 'center', editable: true },
  { key: 'fty_equip_remark', label: 'FTY Equipment remark', group: 'core', align: 'center', editable: true },
  { key: 'new_swed', label: 'New SWED (Exgo)', group: 'core', align: 'center', editable: true, type: 'date' },
  { key: 'late_vb_reason', label: 'Late VB Reason', group: 'core', align: 'center', editable: true },

  { key: 'quantity_prs', label: 'Quantity (prs)', group: 'qty', align: 'right', editable: true, type: 'number', decimals: 0 },
  { key: 'ctns', label: 'CTNS', group: 'qty', align: 'right', editable: true, type: 'number', decimals: 0 },
  { key: 'nw_kgs', label: 'N.W (kgs)', group: 'qty', align: 'right', editable: true, type: 'number', decimals: 2 },
  { key: 'gw_kgs', label: 'G.W (kgs)', group: 'qty', align: 'right', editable: true, type: 'number', decimals: 2 },
  { key: 'cbm', label: 'CBM', group: 'qty', align: 'right', editable: true, type: 'number', decimals: 3 },

  { key: 'rtd', label: 'Requested ready date (RTD)', group: 'date', align: 'center', editable: true, type: 'date' },
  { key: 'swed', label: 'Ship Window End Date', group: 'date', align: 'center', editable: true, type: 'date' },
  { key: 'est_crd_in_vb', label: 'Est Cargo Ready date in VB', group: 'date', align: 'center', editable: true, type: 'date' },
  { key: 'actual_ship_date', label: 'Actual Ship Date', group: 'date', align: 'center', editable: true, type: 'date' },

  { key: 'unit_price_usd', label: 'Unit price (usd)', group: 'finance', align: 'right', editable: true, type: 'number', decimals: 2 },
  { key: 'total_fob_amount', label: 'Total FOB amount', group: 'finance', align: 'right', editable: false, type: 'number', decimals: 2 },
  { key: 'extra_cost_usd', label: 'Extra cost (usd)', group: 'finance', align: 'right', editable: true, type: 'number', decimals: 2 },
  { key: 'nexus_invoice_amount', label: 'Nexus invoice amount (usd)', group: 'finance', align: 'right', editable: false, type: 'number', decimals: 2 },
  { key: 'hts_code', label: 'HTS Code', group: 'finance', align: 'center', editable: true },
  { key: 'po_category', label: 'PO Category', group: 'finance', align: 'center', editable: true },
  { key: 'season', label: 'Season', group: 'finance', align: 'center', editable: true },
  { key: 'vendor_name', label: 'Vendor name', group: 'finance', align: 'center', editable: true },
  { key: 'buyer_name', label: 'Buyer Name', group: 'finance', align: 'center', editable: true },
  { key: 'final_destination_nxs', label: 'Final Destination_Nxs', group: 'finance', align: 'center', editable: true },

  { key: 'vessel_flight_no', label: 'Vessel or Flight no.', group: 'vessel', align: 'center', editable: true },
  { key: 'vessel_flight_etd', label: 'Vessel or Flight ETD', group: 'vessel', align: 'center', editable: true, type: 'date' },
  { key: 'vessel_atd', label: 'Vessel or Flight ATD (Departed)', group: 'vessel', align: 'center', editable: true, type: 'date' },
  { key: 'container_no', label: 'Cont/Truck no.', group: 'vessel', align: 'center', editable: true },
  { key: 'seal_no', label: 'Seal No.', group: 'vessel', align: 'center', editable: true },
  { key: 'place_of_delivery', label: 'Place of Delivery', group: 'vessel', align: 'center', editable: true },
  { key: 'final_destination', label: 'Final Destination', group: 'vessel', align: 'center', editable: true },
  { key: 'si_vgm_cutoff', label: 'SI/VGM cut-off date/time', group: 'vessel', align: 'center', editable: true, type: 'datetime' },
  { key: 'place_of_cfs_cy', label: 'Place of CFS/CY drop off', group: 'vessel', align: 'center', editable: true },
  { key: 'cfs_cy_cutoff', label: 'CFS/CY Cut-off date/time', group: 'vessel', align: 'center', editable: true, type: 'datetime' },
  { key: 'exit_factory_datetime', label: 'Exit Factory date/time', group: 'vessel', align: 'center', editable: true, type: 'datetime' },
  { key: 'fi_di_schedule', label: 'FI/DI schedule', group: 'vessel', align: 'center', editable: true, type: 'date' },
  { key: 'actual_fi_date', label: 'Actual FI Date', group: 'vessel', align: 'center', editable: true, type: 'date' },
  { key: 'inspection_status', label: 'Inspection Status', group: 'vessel', align: 'center', editable: true },
  { key: 'no_of_micro_pak', label: 'No. of Micro pak (strip)', group: 'vessel', align: 'right', editable: true, type: 'number', decimals: 0 },
  { key: 'sync_ls' as keyof LoadPlanRow, label: 'SYNC', group: 'invoice', align: 'center', editable: false },
];

const STORAGE_KEY = 'wsv_load_plan_state_v1';
const BLANKS_TOKEN = '__BLANK__';

// Các trường thông tin RIÊNG của từng PO (hiển thị theo từng thẻ PO bên dưới).
// Mọi trường còn lại trong COLUMNS sẽ được gom lên khu "Thông tin chung lô hàng (Shipment)" chỉ hiển thị 1 lần.
const PO_SPECIFIC_KEYS = new Set<keyof LoadPlanRow>([
  'pp_number',
  'po_number',
  'factory_po_number',
  'buyer_item_number',
  'color_description',
  'destination_country',
  'warehouse_code',
  'style_description',
  'gender',
  'order_type',
  'quantity_prs',
  'ctns',
  'nw_kgs',
  'gw_kgs',
  'cbm',
  'rtd',
  'swed',
  'new_swed',
  'swed_month',
  'deadline_booking',
  'unit_price_usd',
  'total_fob_amount',
  'extra_cost_usd',
  'nexus_invoice_amount',
  'hts_code',
  'po_category',
  'season',
  'sync_ls' as keyof LoadPlanRow,
]);

function recalcRow(r: LoadPlanRow): LoadPlanRow {
  const swedMonth = calcSwedMonth(r.swed) || r.swed_month || '';
  const deadline = calcDeadlineBooking(r.swed, r.order_type);
  const vbWarn = calcVbWarning(deadline, r.vendor_booking_no);
  const qty = Number(r.quantity_prs) || 0;
  const price = Number(r.unit_price_usd) || 0;
  const extra = Number(r.extra_cost_usd) || 0;
  const fob = Math.round(qty * price * 100) / 100;
  const nxsAmt = Math.round((fob + extra) * 100) / 100;
  const nw = r.nw_kgs !== null && r.nw_kgs !== undefined ? Math.round(Number(r.nw_kgs) * 100) / 100 : null;
  const gw = r.gw_kgs !== null && r.gw_kgs !== undefined ? Math.round(Number(r.gw_kgs) * 100) / 100 : null;
  const cbm = r.cbm !== null && r.cbm !== undefined ? Math.round(Number(r.cbm) * 1000) / 1000 : null;

  return {
    ...r,
    swed_month: swedMonth,
    deadline_booking: deadline,
    vb_status_warning: vbWarn,
    total_fob_amount: fob,
    nexus_invoice_amount: nxsAmt,
    nw_kgs: nw,
    gw_kgs: gw,
    cbm,
    cutoff_time: r.cutoff_time ?? r.cfs_cy_cutoff ?? null,
    cfs_cy_cutoff: r.cfs_cy_cutoff ?? r.cutoff_time ?? null,
  };
}

function formatCellValue(val: unknown, col: ColumnDef): string {
  if (val === null || val === undefined || val === '') return '';
  if (col.type === 'date') return formatDateDisplay(String(val));
  if (col.type === 'datetime') return formatDateTimeDisplay(String(val));
  if (col.type === 'number') {
    const num = Number(val);
    if (!Number.isFinite(num)) return '';
    const dec = col.decimals ?? 0;
    return num.toLocaleString('en-US', {
      minimumFractionDigits: dec,
      maximumFractionDigits: dec,
    });
  }
  return String(val);
}

function rawFilterToken(val: unknown, col: ColumnDef): string {
  if (val === null || val === undefined || String(val).trim() === '') return BLANKS_TOKEN;
  const disp = formatCellValue(val, col);
  return disp.trim() === '' ? BLANKS_TOKEN : disp;
}

export default function LoadPlanPage() {
  const { hasPermission } = useAuth();
  const canEditAll = hasPermission('load_plan', 'edit');
  const canSyncTruckSeal = hasPermission('load_plan', 'sync_eir_truck_seal');
  const canEditColumn = (colKey: keyof LoadPlanRow) =>
    canEditAll || (canSyncTruckSeal && (colKey === 'container_no' || colKey === 'seal_no'));
  const [rows, setRows] = useState<LoadPlanRow[]>([]);

  const handleBulkEdit = () => {
    if (selectedIds.length === 0) return;
    const idSet = new Set(selectedIds);
    const val = bulkEditValue.trim();
    setRows((prev) =>
      prev.map((r: any) => {
        if (!idSet.has(r.id)) return r;
        const updated = { ...r, [bulkEditField]: val };
        return typeof recalcRow === 'function' ? recalcRow(updated) : updated;
      })
    );
    setBulkEditOpen(false); setBulkEditColSearch('');
    setBulkEditValue('');
  };
  const { locale } = useLanguage();
  const isVi = locale === 'vi';
  const [exitDayTab, setExitDayTab] = useState<string>('ALL');
  const [showExitDetail, setShowExitDetail] = useState(false);
  const [showExportMenu, setShowExportMenu] = useState(false);
  const [showCreateModal, setShowCreateModal] = useState(false);

  const exit3Days = useMemo(() => {
    const pad = (n: number) => String(n).padStart(2, '0');
    const toKey = (d: Date) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const fmtLabel = (d: Date) => `${pad(d.getDate())}-${months[d.getMonth()]}`;

    const base = new Date();
    base.setHours(0, 0, 0, 0);
    const parseExitDateKey = (val: unknown): string => {
      const s = String(val ?? '').trim();
      if (!s) return '';
      // Lay phan ngay YYYY-MM-DD (bo qua phan gio)
      const iso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
      if (iso) return `${iso[1]}-${pad(Number(iso[2]))}-${pad(Number(iso[3]))}`;
      const dmy = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
      if (dmy) return `${dmy[3]}-${pad(Number(dmy[2]))}-${pad(Number(dmy[1]))}`;
      const dt = new Date(s);
      if (!Number.isNaN(dt.getTime())) return toKey(dt);
      return '';
    };

    const todayKey = toKey(base);
    const yestD = new Date(base); yestD.setDate(base.getDate() - 1);
    const tmrwD = new Date(base); tmrwD.setDate(base.getDate() + 1);
    const yestKey = toKey(yestD);
    const tmrwKey = toKey(tmrwD);

    const dateSet = new Set<string>();
    (rows || []).forEach((r: any) => {
      const k = parseExitDateKey(r?.exit_factory_datetime);
      if (k) dateSet.add(k);
    });

    const sortedDates = Array.from(dateSet).sort();
    const pastDates = sortedDates.filter((k) => k < todayKey).slice(-2); // 2 ngay gan nhat truoc hom nay
    const futureDates = sortedDates.filter((k) => k > todayKey).slice(0, 5); // 5 ngay gan nhat trong tuong lai
    const finalKeys = [...pastDates, todayKey, ...futureDates];

    const days = finalKeys.map((key) => {
      const [yy, mm, dd] = key.split('-').map(Number);
      const d = new Date(yy, mm - 1, dd);
      const label = fmtLabel(d);
      const isYest = key === yestKey;
      const isToday = key === todayKey;
      const isTmrw = key === tmrwKey;
      return {
        id: `D_${key}`,
        key,
        label,
        titleVi: isYest ? 'Hôm qua' : isToday ? 'Hôm nay' : isTmrw ? 'Ngày mai' : label,
        titleEn: isYest ? 'Yesterday' : isToday ? 'Today' : isTmrw ? 'Tomorrow' : label,
      };
    });

    const parseDateKey = (val: unknown): string => {
      const s = String(val ?? '').trim();
      if (!s) return '';
      // YYYY-MM-DD
      const iso = s.match(/(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
      if (iso) return `${iso[1]}-${pad(Number(iso[2]))}-${pad(Number(iso[3]))}`;
      // DD-MMM-YYYY or DD/MMM/YYYY
      const dmyStr = s.match(/(\d{1,2})[-/\s]([A-Za-z]{3})[-/\s](\d{4})/);
      if (dmyStr) {
        const mi = months.findIndex((m) => m.toLowerCase() === dmyStr[2].toLowerCase());
        if (mi >= 0) return `${dmyStr[3]}-${pad(mi + 1)}-${pad(Number(dmyStr[1]))}`;
      }
      // DD/MM/YYYY or DD-MM-YYYY
      const dmy = s.match(/(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
      if (dmy) return `${dmy[3]}-${pad(Number(dmy[2]))}-${pad(Number(dmy[1]))}`;
      const dt = new Date(s);
      if (!Number.isNaN(dt.getTime())) return toKey(dt);
      return '';
    };

    const byKey = new Map<string, LoadPlanRow[]>();
    for (const d of days) byKey.set(d.key, []);
    for (const r of rows) {
      const dk = parseDateKey((r as any).exit_factory_datetime ?? (r as any).exit_factory ?? (r as any).exit_factory_date);
      if (dk && byKey.has(dk)) {
        byKey.get(dk)!.push(r);
      }
    }

    const toNum = (v: unknown) => {
      const n = Number(String(v ?? '').replace(/,/g, '').trim());
      return Number.isFinite(n) ? n : 0;
    };

    const sumStats = (list: LoadPlanRow[]) => {
      const invSet = new Set(
        list.map((r) => String((r as any).invoice_no ?? (r as any).invoice_number ?? '').trim()).filter(Boolean)
      );
      return {
        rows: list,
        count: list.length,
        invoices: invSet.size || list.length,
        prs: list.reduce((s, r) => s + toNum((r as any).quantity_prs ?? (r as any).qty), 0),
        ctns: list.reduce((s, r) => s + toNum((r as any).ctns ?? (r as any).ctns), 0),
        cbm: list.reduce((s, r) => s + toNum((r as any).cbm), 0),
        gw: list.reduce((s, r) => s + toNum((r as any).gw_kgs ?? (r as any).gw ?? (r as any).gross_weight), 0),
      };
    };

    const allRows = days.flatMap((d) => byKey.get(d.key) || []);
    return {
      days: days.map((d) => ({ ...d, ...sumStats(byKey.get(d.key) || []) })),
      all: sumStats(allRows),
    };
  }, [rows]);
  const [viewMode, setViewMode] = useState<'active' | 'archived'>('active');
  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const SYNCED_LS_KEY = 'wsv_load_plan_synced_pos_v1';
  const [syncedLsPos, setSyncedLsPos] = useState<Set<string>>(() => new Set());
  useEffect(() => {
    try {
      const raw = localStorage.getItem(SYNCED_LS_KEY);
      if (raw) setSyncedLsPos(new Set(JSON.parse(raw) as string[]));
    } catch {}
  }, []);
  const overdueLsItems: OverdueSyncItem[] = useMemo(() => {
    const now = new Date();
    const todayMs = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
    const seen = new Set<string>();
    const list: OverdueSyncItem[] = [];
    for (const r of rows) {
      const fpo = String(r.factory_po_number || (r as any).factory_po || (r as any).fpo || '').trim().toUpperCase();
      if (!fpo || syncedLsPos.has(fpo) || seen.has(fpo)) continue;
      const rawDate = String(r.exit_factory_datetime || '').trim();
      if (!rawDate) continue;
      const m = rawDate.match(/(\d{4})-(\d{2})-(\d{2})/);
      if (!m) continue;
      const exitMs = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])).getTime();
      const diffDays = Math.floor((todayMs - exitMs) / 86400000);
      if (diffDays > 2) {
        seen.add(fpo);
        list.push({
          po: fpo,
          invoice: String(r.invoice_no || '').trim() || undefined,
          refDate: `${m[3]}/${m[2]}/${m[1]}`,
          daysOverdue: diffDays,
          reason: 'Quá hạn Exit Factory',
        });
      }
    }
    return list;
  }, [rows, syncedLsPos]);

  useEffect(() => {
    let active = true;
    (async () => {
      try {
        const { data, error } = await supabase
          .from('sync_po_status')
          .select('po_key, is_synced')
          .eq('module_key', 'load_plan');
        if (error) {
          console.error('[sync_po_status] Load error (load_plan):', error.message || error);
          return;
        }
        if (!active || !Array.isArray(data)) return;
        const dbSynced = new Set<string>();
        for (const row of data) {
          const key = String(row.po_key || '').trim().toUpperCase();
          if (!key) continue;
          if (row.is_synced) dbSynced.add(key);
        }
        try {
          window.localStorage.setItem('wsv_load_plan_synced_pos_v1', JSON.stringify(Array.from(dbSynced)));
        } catch {}
        if (active) {
          setSyncedLsPos(dbSynced);
        }
      } catch (e) {
        console.error('[sync_po_status] Load exception (load_plan):', e);
      }
    })();
    return () => { active = false; };
  }, []);

  const persistSyncedLsPos = (next: Set<string>) => {
    const prevSet = syncedLsPos;
    const normalizedNext = new Set(Array.from(next).map((k) => String(k || '').trim().toUpperCase()).filter(Boolean));
    setSyncedLsPos(normalizedNext);
    try {
      window.localStorage.setItem('wsv_load_plan_synced_pos_v1', JSON.stringify(Array.from(normalizedNext)));
    } catch {}
    void (async () => {
      try {
        const nowIso = new Date().toISOString();
        const added = Array.from(normalizedNext).filter((k) => !prevSet.has(k));
        const removed = Array.from(prevSet).filter((k) => !normalizedNext.has(k));
        if (added.length > 0) {
          const { error } = await supabase.from('sync_po_status').upsert(
            added.map((po_key) => ({ module_key: 'load_plan', po_key, is_synced: true, updated_at: nowIso })),
            { onConflict: 'module_key,po_key' }
          );
          if (error) console.error('[sync_po_status] Upsert error (load_plan):', error.message || error);
        }
        if (removed.length > 0) {
          const { error } = await supabase
            .from('sync_po_status')
            .delete()
            .eq('module_key', 'load_plan')
            .in('po_key', removed);
          if (error) console.error('[sync_po_status] Delete error (load_plan):', error.message || error);
        }
      } catch (e) {
        console.error('[sync_po_status] Save exception (load_plan):', e);
      }
    })();
  };
  const [syncingLS, setSyncingLS] = useState(false);
  const [lsModal, setLsModal] = useState<Omit<SyncModalProps, 'onClose' | 'onConfirm'>>({
    open: false,
    mode: 'confirm_ls',
    title: '',
  });
  const [lsAutoCloseSec, setLsAutoCloseSec] = useState<number | null>(null);
  const [pendingLsPayload, setPendingLsPayload] = useState<{
    pos: string[];
    invoiceNos: string[];
    shipDate: string;
    bookingNo: string;
    groups?: Array<{ invoiceNo: string; bookingNo: string; shipDate: string; pos: string[] }>;
  } | null>(null);

  useEffect(() => {
    if (!lsModal.open || lsModal.mode !== 'result' || !lsModal.ok) {
      setLsAutoCloseSec(null);
      return;
    }
    setLsAutoCloseSec(10);
    const interval = setInterval(() => {
      setLsAutoCloseSec((prev) => {
        if (prev === null || prev <= 1) {
          clearInterval(interval);
          setLsModal((m) => ({ ...m, open: false }));
          return null;
        }
        return prev - 1;
      });
    }, 1000);
    return () => clearInterval(interval);
  }, [lsModal.open, lsModal.mode, lsModal.ok]);

  const handleSyncLS = async () => {
    if (selectedIds.length === 0 || syncingLS) return;

    const pickedRows = rows.filter((r, i) => selectedIds.includes(getRowKey(r, i)));
    const invoiceNos = Array.from(
      new Set(pickedRows.map((r) => String(r.invoice_no || '').trim()).filter(Boolean))
    );

    if (invoiceNos.length === 0) {
      alert('Các dòng đã chọn chưa có số Invoice number.');
      return;
    }

    const invSet = new Set(invoiceNos);
    const invoiceRows = rows.filter((r) => invSet.has(String(r.invoice_no || '').trim()));

    const pos = Array.from(
      new Set(invoiceRows.map((r) => String(r.factory_po_number || '').trim()).filter(Boolean))
    );
    const firstWithDate = invoiceRows.find((r) => String(r.exit_factory_datetime || '').trim());
    const shipDate = firstWithDate ? String(firstWithDate.exit_factory_datetime).trim().slice(0, 10) : '';
    const firstWithBk = invoiceRows.find((r) => String(r.vendor_booking_no || '').trim());
    const bookingNo = firstWithBk ? String(firstWithBk.vendor_booking_no).trim() : '';

    if (pos.length === 0) {
      alert('Không tìm thấy Factory PO Number nào trong Invoice đã chọn.');
      return;
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(shipDate)) {
      alert(`Chưa có hoặc sai định dạng ngày Exit Factory (cần YYYY-MM-DD): "${shipDate}"`);
      return;
    }

    const groups = invoiceNos.map((invNo) => {
      const invRows = invoiceRows.filter((r) => String(r.invoice_no || '').trim() === invNo);
      const invPos = Array.from(
        new Set(invRows.map((r) => String(r.factory_po_number || '').trim()).filter(Boolean))
      );
      const dRow = invRows.find((r) => String(r.exit_factory_datetime || '').trim());
      const invShipDate = dRow ? String(dRow.exit_factory_datetime).trim().slice(0, 10) : shipDate;
      const bRow = invRows.find((r) => String(r.vendor_booking_no || '').trim());
      const invBookingNo = bRow ? String(bRow.vendor_booking_no).trim() : '';
      return { invoiceNo: invNo, bookingNo: invBookingNo, shipDate: invShipDate, pos: invPos };
    }).filter((g) => g.pos.length > 0);

    setPendingLsPayload({ pos, invoiceNos, shipDate, bookingNo, groups });
    setLsModal({
      open: true,
      mode: 'confirm_ls',
      title: 'Xác nhận SyncLS (Auto Record)',
      pos,
      defaultDate: shipDate,
    });
    return;
  };

  const executeSyncLS = async ({ date, note }: { date: string; note: string }) => {
    if (!pendingLsPayload) return;
    const { pos } = pendingLsPayload;
    const shipDate = date;
    const bookingNo = (note || pendingLsPayload.bookingNo || '').trim();
    setLsModal((prev) => ({ ...prev, loading: true }));

    setSyncingLS(true);
    try {
      const res = await fetch('/api/sync-lightspray', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          pos,
          shipDate,
          bookingNo,
          groups: (pendingLsPayload.groups || []).map((g) => ({
            ...g,
            shipDate: date || g.shipDate,
            bookingNo: g.bookingNo || (note || '').trim(),
          })),
          commit: true,
        }),
      });
      const data = await res.json();
      if (!res.ok || !data.ok) {
        setLsModal({
          open: true,
          mode: 'result',
          ok: false,
          title: 'SyncLS thất bại',
          output: String(data?.output || ''),
        });
      } else {
        if (String(data.output || '').includes('DA BAM RECORD!')) {
          const nextSynced = new Set(syncedLsPos);
          pos.forEach((pItem: string) => {
            const k = String(pItem || '').trim().toUpperCase();
            if (k) nextSynced.add(k);
          });
          persistSyncedLsPos(nextSynced);
        }
        setLsModal({
          open: true,
          mode: 'result',
          ok: true,
          title: 'SyncLS thành công!',
          output: String(data.output || ''),
        });
      }
    } catch (err) {
      alert(`Lỗi gọi API SyncLS: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setSyncingLS(false);
    }
  };
  const [bulkEditOpen, setBulkEditOpen] = useState(false);
  const [bulkEditField, setBulkEditField] = useState('swed_month');
  const [bulkEditValue, setBulkEditValue] = useState('');
  const [bulkEditColSearch, setBulkEditColSearch] = useState('');
  const [archiveModalOpen, setArchiveModalOpen] = useState(false);
  const [archiveReason, setArchiveReason] = useState('Shipment completed');
  const [deleteModalOpen, setDeleteModalOpen] = useState(false);
  const [deleteReason, setDeleteReason] = useState('');

  const formatArchiveTimestamp = () => {
    const d = new Date();
    const hh = String(d.getHours()).padStart(2, '0');
    const mm = String(d.getMinutes()).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    const months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    return hh + ':' + mm + ' / ' + day + '-' + months[d.getMonth()] + '-' + d.getFullYear();
  };

  const getRowKey = (r: any, idx: number) =>
    String(r?.id ?? r?.invoice_no ?? ((r?.factory_po_number ?? 'row') + '_' + idx));;

  const activeCount = rows.filter((r: any) => !r.isArchived).length;
  const archivedCount = rows.filter((r: any) => Boolean(r.isArchived)).length;

  const handleConfirmArchive = () => {
    const reason = archiveReason.trim() || 'Shipment completed';
    const ts = formatArchiveTimestamp();
    setRows((prev: any[]) =>
      prev.map((r, i) =>
        selectedIds.includes(getRowKey(r, i))
          ? { ...r, isArchived: true, archiveReason: reason, archivedAt: ts }
          : r
      )
    );
    setSelectedIds([]);
    setArchiveModalOpen(false);
    setArchiveReason('Shipment completed');
    void logLoadPlanAudit({
      action: 'archive',
      targetRef: selectedIds.length === 1 ? selectedIds[0] : `${selectedIds.length} rows`,
      details: { reason, archivedAt: ts, keys: selectedIds },
    });
  };

  const handleConfirmDelete = () => {
    const reason = deleteReason.trim();
    if (!reason) return;
    const ts = formatArchiveTimestamp();
    const idsToDelete = [...selectedIds];
    const deletedRowsMeta = rows
      .filter((r, i) => idsToDelete.includes(getRowKey(r, i)))
      .map((r: any) => ({
        fpo: r.wsv_po_number || r.factory_po_number || '',
        po: r.po_number || '',
        invoice: r.invoice_no || '',
        equip_type: r.equip_type || '',
        qty: r.quantity_prs || 0,
      }));

    setRows((prev: any[]) =>
      prev.filter((r, i) => !idsToDelete.includes(getRowKey(r, i)))
    );
    setSelectedIds([]);
    setDeleteModalOpen(false);
    setDeleteReason('');
    void logLoadPlanAudit({
      action: 'delete',
      targetRef: idsToDelete.length === 1 ? idsToDelete[0] : `${idsToDelete.length} rows`,
      details: { reason, deletedAt: ts, keys: idsToDelete, deletedRows: deletedRowsMeta },
    });
  };

  const handleRestoreRows = (keys: string[]) => {
    setRows((prev: any[]) =>
      prev.map((r, i) =>
        keys.includes(getRowKey(r, i))
          ? { ...r, isArchived: false, archiveReason: undefined, archivedAt: undefined }
          : r
      )
    );
    setSelectedIds((prev) => prev.filter((k) => !keys.includes(k)));
  };
  const [baselineHeaders, setBaselineHeaders] = useState<ImportedHeaderInfo[] | null>(null);
  const [pendingImport, setPendingImport] = useState<{
    fileName: string;
    sheetName: string;
    rows: LoadPlanRow[];
    schemaCheck: LoadPlanSchemaCheck;
  } | null>(null);
  const [searchText, setSearchText] = useState('');
  const [columnFilters, setColumnFilters] = useState<Record<string, string[]>>({});
  const [openFilterCol, setOpenFilterCol] = useState<string | null>(null);
  const [filterSearchQuery, setFilterSearchQuery] = useState('');
  const [draftSelectedTokens, setDraftSelectedTokens] = useState<string[]>([]);

  const [showInvoiceCols, setShowInvoiceCols] = useState(true);
  const [hiddenCols, setHiddenCols] = useState<string[]>([]);
  const [showColumnMenu, setShowColumnMenu] = useState(false);
  const [currentUserId, setCurrentUserId] = useState<string | null>(null);
  const [hiddenColsLoaded, setHiddenColsLoaded] = useState(false);

  const [poPasteText, setPoPasteText] = useState('');
  const [poFilterList, setPoFilterList] = useState<string[] | null>(null);
  const [showPasteModal, setShowPasteModal] = useState(false);

  const [editingCell, setEditingCell] = useState<{ rowIdx: number; key: keyof LoadPlanRow } | null>(null);
  const [editValue, setEditValue] = useState('');
  const [statusMsg, setStatusMsg] = useState<string | null>(null);

  // Tự động đóng thanh thông báo sau 3 giây
  useEffect(() => {
    if (!statusMsg) return;
    const timer = setTimeout(() => setStatusMsg(null), 3000);
    return () => clearTimeout(timer);
  }, [statusMsg]);
  const [hydrated, setHydrated] = useState(false);

  // Highlight dòng & cột khi click chuột (dòng ngang đậm hơn cột dọc)
  const [activeCell, setActiveCell] = useState<{ rowIdx: number; colKey: keyof LoadPlanRow } | null>(null);

  // Bôi đen chọn vùng ô kiểu Excel (hỗ trợ cả header rowIdx = -1)
  const tableRef = useRef<HTMLTableElement>(null);
  const selRef = useRef<{ start: { r: number; c: number } | null; end: { r: number; c: number } | null }>({
    start: null,
    end: null,
  });
  const isDraggingRef = useRef(false);
  const [hasSelection, setHasSelection] = useState(false);

  // Modal chi tiết Invoice (tự co số cột vừa khít chiều ngang khi zoom 50%–500%)
  const [selectedInvoiceModalNo, setSelectedInvoiceModalNo] = useState<string | null>(null);
  const [modalZoom, setModalZoom] = useState<number>(125);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const filterPopoverRef = useRef<HTMLDivElement>(null);

  const cloudLoadedRef = useRef(false);
  const skipNextSaveRef = useRef(true);
  const lastSyncedRowsRef = useRef<LoadPlanRow[]>([]);
  const lastSyncedUpdatedAtRef = useRef<string | null>(null);

  useEffect(() => {
    let active = true;
    (async () => {
      try {
        const { data, error } = await supabase
          .from('load_plan_state')
          .select('rows, baseline_headers, updated_at')
          .eq('id', 'main')
          .maybeSingle();
        if (!error && data && active) {
          if ((data as any).updated_at) lastSyncedUpdatedAtRef.current = (data as any).updated_at;
          if (Array.isArray(data.rows) && data.rows.length > 0) {
            skipNextSaveRef.current = true;
            const normalized = data.rows.map(recalcRow);
            lastSyncedRowsRef.current = JSON.parse(JSON.stringify(normalized));
            setRows(normalized.map(recalcRow));
          }
          if (Array.isArray(data.baseline_headers) && data.baseline_headers.length > 0) {
            setBaselineHeaders(data.baseline_headers);
          }
        } else if (error) {
          console.error('Failed to load Load Plan from Supabase:', error);
        }
      } catch (err) {
        console.error('Failed to load Load Plan from Supabase:', err);
      } finally {
        if (active) cloudLoadedRef.current = true;
      }
    })();
    return () => { active = false; };
  }, []);

  useEffect(() => {
    if (!hydrated || !cloudLoadedRef.current || rows.length === 0) return;
    if (skipNextSaveRef.current) {
      skipNextSaveRef.current = false;
      return;
    }
    if (!lastSyncedUpdatedAtRef.current) {
      return;
    }
    const timer = setTimeout(async () => {
      try {
        const { data: latestMeta } = await supabase
          .from('load_plan_state')
          .select('updated_at, rows')
          .eq('id', 'main')
          .maybeSingle();

        let rowsToSave: LoadPlanRow[] = rows;

        if (
          lastSyncedUpdatedAtRef.current &&
          latestMeta?.updated_at &&
          latestMeta.updated_at !== lastSyncedUpdatedAtRef.current &&
          Array.isArray(latestMeta.rows)
        ) {
          const getMergeKey = (r: any, idx: number) =>
            String(r?.id ?? '').trim() ||
            `${String(r?.invoice_no ?? '').trim()}|${String(r?.factory_po_number ?? '').trim()}|${String(r?.po_number ?? '').trim()}|${idx}`;

          const baseMap = new Map<string, any>();
          lastSyncedRowsRef.current.forEach((r, i) => baseMap.set(getMergeKey(r, i), r));

          const localMap = new Map<string, any>();
          rows.forEach((r, i) => localMap.set(getMergeKey(r, i), r));

          const serverMap = new Map<string, any>();
          (latestMeta.rows as any[]).forEach((r, i) => serverMap.set(getMergeKey(r, i), r));

          // Giu toan bo dong moi nhat tu server va chi ap dung dung cac o ma tab nay vua thay doi
          const mergedList: LoadPlanRow[] = (latestMeta.rows as any[]).map((serverRow, idx) => {
            const k = getMergeKey(serverRow, idx);
            const baseRow = baseMap.get(k);
            const localRow = localMap.get(k);
            if (!localRow) return serverRow;
            if (!baseRow) return { ...serverRow, ...localRow };

            const mergedRow: any = { ...serverRow };
            const allKeys = new Set([...Object.keys(baseRow), ...Object.keys(localRow)]);
            for (const field of allKeys) {
              const baseVal = JSON.stringify(baseRow[field] ?? null);
              const localVal = JSON.stringify(localRow[field] ?? null);
              if (localVal !== baseVal) {
                mergedRow[field] = localRow[field];
              }
            }
            return recalcRow(mergedRow);
          });

          // Them cac dong moi duoc tao o tab nay (chua co tren server)
          rows.forEach((localRow, idx) => {
            const k = getMergeKey(localRow, idx);
            if (!serverMap.has(k) && !baseMap.has(k)) {
              mergedList.push(localRow);
            }
          });

          rowsToSave = mergedList;
        }

        const newUpdatedAt = new Date().toISOString();
        const { error: saveErr } = await supabase.from('load_plan_state').upsert({
          id: 'main',
          rows: rowsToSave,
          baseline_headers: baselineHeaders,
          updated_at: newUpdatedAt,
        });
        if (!saveErr) {
          lastSyncedUpdatedAtRef.current = newUpdatedAt;
        }
        if (saveErr) {
          console.error('Failed to save Load Plan to Supabase:', { message: saveErr.message, code: saveErr.code, details: saveErr.details, hint: saveErr.hint });
          setStatusMsg(`Cảnh báo: Chưa lưu được Load Plan lên Supabase (${saveErr.message}).`);
        } else {
          for (const r of rows as any[]) {
            const rawSeal = String(r?.seal_no || '').trim();
            if (!rawSeal) continue;
            await verifyAndConsumeSeals({
              rawSealInput: rawSeal,
              truckNumber: String(r?.container_no || r?.truck_no || '').trim() || null,
              releasedDate: r?.ex_factory_date || r?.etd || new Date().toISOString().slice(0, 10),
              invoiceNo: String(r?.invoice_no || '').trim() || null,
              sourceModule: 'load_plan',
              consume: true,
            });
          }
        }
      } catch (err) {
        console.error('Failed to save Load Plan to Supabase:', err);
      }
    }, 800);
    return () => clearTimeout(timer);
  }, [hydrated, rows, baselineHeaders]);

  useEffect(() => {
    try {
      const raw = window.localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed.rows)) setRows(parsed.rows.map(recalcRow));
        if (Array.isArray(parsed.baselineHeaders)) setBaselineHeaders(parsed.baselineHeaders);
        if (typeof parsed.showInvoiceCols === 'boolean') setShowInvoiceCols(parsed.showInvoiceCols);
        // hiddenCols duoc nap rieng theo tung user o effect ben duoi
        if (parsed.columnFilters && typeof parsed.columnFilters === 'object') {
          setColumnFilters(parsed.columnFilters);
        }
        if (Array.isArray(parsed.poFilterList)) setPoFilterList(parsed.poFilterList);
        if (typeof parsed.searchText === 'string') setSearchText(parsed.searchText);
      }
    } catch {
      // ignore storage errors
    } finally {
      setHydrated(true);
    }
  }, []);

  useEffect(() => {
    if (!hydrated) return;
    try {
      window.localStorage.setItem(
        STORAGE_KEY,
        JSON.stringify({
          rows,
          baselineHeaders,
          showInvoiceCols,
          columnFilters,
          poFilterList,
          searchText,
        })
      );
    } catch {
      // ignore storage errors
    }
  }, [hydrated, rows, baselineHeaders, showInvoiceCols, columnFilters, poFilterList, searchText]);

  // Lay user.id hien tai de tach cau hinh an/hien cot rieng cho tung user
  useEffect(() => {
    let active = true;
    (async () => {
      try {
        const { data } = await supabase.auth.getUser();
        const uid = data?.user?.id || 'guest';
        if (!active) return;
        setCurrentUserId(uid);
        const raw = window.localStorage.getItem('wsv_load_plan_hidden_cols_' + uid);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (Array.isArray(parsed)) setHiddenCols(parsed);
        } else {
          setHiddenCols([]);
        }
      } catch {
        if (active) setHiddenCols([]);
      } finally {
        if (active) setHiddenColsLoaded(true);
      }
    })();
    return () => { active = false; };
  }, []);

  // Luu rieng hiddenCols theo tung user (khong anh huong nguoi khac)
  useEffect(() => {
    if (!hiddenColsLoaded || !currentUserId) return;
    try {
      window.localStorage.setItem('wsv_load_plan_hidden_cols_' + currentUserId,
        JSON.stringify(hiddenCols)
      );
    } catch {
      // ignore storage errors
    }
  }, [hiddenCols, currentUserId, hiddenColsLoaded]);

  useEffect(() => {
    const onDocClick = (e: MouseEvent) => {
      if (filterPopoverRef.current && !filterPopoverRef.current.contains(e.target as Node)) {
        setOpenFilterCol(null);
      }
    };
    if (openFilterCol) {
      document.addEventListener('mousedown', onDocClick);
    }
    return () => document.removeEventListener('mousedown', onDocClick);
  }, [openFilterCol]);

  const handleExportShipmentDetails = async () => {
    setShowExportMenu(false);
    const sourceRows = selectedIds.length > 0
      ? rows.filter((r) => r.id && selectedIds.includes(String(r.id)))
      : (exitDayTab === 'ALL' ? filteredRows : displayRows);

    if (!sourceRows || sourceRows.length === 0) {
      alert(isVi ? 'Không có dòng PO nào để xuất Shipment details.' : 'No PO rows available to export.');
      return;
    }

    try {
      const res = await fetch('/templates/shipment-details-template.xlsx');
      if (!res.ok) {
        alert(isVi
          ? 'Chưa tìm thấy file mẫu /templates/shipment-details-template.xlsx.'
          : 'Template /templates/shipment-details-template.xlsx not found.');
        return;
      }
      const buffer = await res.arrayBuffer();
      const ExcelJS = (await import('exceljs')).default;
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buffer);

      const ws = wb.worksheets[0];
      const dataStartRow = 2;
      const templateTotalRowIdx = 9;
      const templateDataCount = templateTotalRowIdx - dataStartRow; // 7 dòng mẫu (row 2..8)

      // Lưu lại style dòng data mẫu (row 2) và dòng TOTAL mẫu (row 9)
      const dataTemplateRow = ws.getRow(dataStartRow);
      const dataRowHeight = dataTemplateRow.height;
      const dataStyles: Array<{ font: any; alignment: any; border: any; fill: any; numFmt: string }> = [];
      for (let c = 1; c <= 16; c++) {
        const cell = dataTemplateRow.getCell(c);
        dataStyles.push({
          font: cell.font ? { ...cell.font } : undefined,
          alignment: cell.alignment ? { ...cell.alignment } : undefined,
          border: cell.border ? { ...cell.border } : undefined,
          fill: cell.fill ? { ...cell.fill } : undefined,
          numFmt: cell.numFmt,
        });
      }

      const totalTemplateRow = ws.getRow(templateTotalRowIdx);
      const totalRowHeight = totalTemplateRow.height;
      const totalStyles: Array<{ font: any; alignment: any; border: any; fill: any; numFmt: string }> = [];
      for (let c = 1; c <= 16; c++) {
        const cell = totalTemplateRow.getCell(c);
        totalStyles.push({
          font: cell.font ? { ...cell.font } : undefined,
          alignment: cell.alignment ? { ...cell.alignment } : undefined,
          border: cell.border ? { ...cell.border } : undefined,
          fill: cell.fill ? { ...cell.fill } : undefined,
          numFmt: cell.numFmt,
        });
      }

      // Xoá các dòng mẫu cũ từ row 2 trở đi trước khi ghi dữ liệu thực tế
      const neededTotalRowIdx = dataStartRow + sourceRows.length;
      if (ws.rowCount >= dataStartRow) {
        ws.spliceRows(dataStartRow, ws.rowCount - dataStartRow + 1);
      }

      const parseExcelDate = (val: unknown): Date | string => {
        if (!val) return '';
        if (val instanceof Date && !Number.isNaN(val.getTime())) return val;
        const s = String(val).trim();
        if (!s) return '';
        const d = new Date(s);
        return Number.isNaN(d.getTime()) ? s : d;
      };

      const toNum = (val: unknown): number => {
        if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
        const n = Number(String(val ?? '').replace(/,/g, '').trim());
        return Number.isFinite(n) ? n : 0;
      };

      // Ghi từng dòng PO thực tế theo đúng style dòng 2 của template
      sourceRows.forEach((r: any, idx: number) => {
        const rowNum = dataStartRow + idx;
        const row = ws.getRow(rowNum);
        const crd = parseExcelDate(r.est_crd_in_vb ?? r.rtd ?? r.cargo_ready_date ?? r.crd);
        const shipEnd = parseExcelDate(r.swed ?? r.ship_window_end_date ?? r.ship_window_end);

        const values = [
          r.po_number ?? '',
          r.factory_po_number ?? '',
          r.color_description ?? '',
          r.destination_country ?? '',
          r.warehouse_code ?? '',
          r.shipment_method ?? '',
          r.style_description ?? '',
          r.order_type ?? r.po_category ?? '',
          toNum(r.quantity_prs),
          toNum(r.ctns),
          toNum(r.nw_kgs),
          toNum(r.gw_kgs),
          toNum(r.cbm),
          crd,
          shipEnd,
          r.vendor_booking_no ?? r.vendor_booking_pts ?? '',
        ];

        for (let c = 1; c <= 16; c++) {
          const cell = row.getCell(c);
          cell.value = values[c - 1];
          const st = dataStyles[c - 1];
          if (st.font) cell.font = st.font;
          if (st.alignment) cell.alignment = st.alignment;
          if (st.border) cell.border = st.border;
          if (st.fill) cell.fill = st.fill;
          if (st.numFmt) cell.numFmt = st.numFmt;
        }
        if (dataRowHeight) row.height = dataRowHeight;
        row.commit();
      });

      // Ghi dòng TOTAL theo đúng style dòng TOTAL của template
      const lastDataRow = dataStartRow + sourceRows.length - 1;
      const totalRow = ws.getRow(neededTotalRowIdx);
      const totalValues: any[] = [
        '', '', '', '', '', '', '', 'TOTAL',
        { formula: `SUBTOTAL(9,I${dataStartRow}:I${lastDataRow})` },
        { formula: `SUBTOTAL(9,J${dataStartRow}:J${lastDataRow})` },
        { formula: `SUBTOTAL(9,K${dataStartRow}:K${lastDataRow})` },
        { formula: `SUBTOTAL(9,L${dataStartRow}:L${lastDataRow})` },
        { formula: `SUBTOTAL(9,M${dataStartRow}:M${lastDataRow})` },
        '', '', '',
      ];
      for (let c = 1; c <= 16; c++) {
        const cell = totalRow.getCell(c);
        cell.value = totalValues[c - 1];
        const st = totalStyles[c - 1];
        if (st.font) cell.font = st.font;
        if (st.alignment) cell.alignment = st.alignment;
        if (st.border) cell.border = st.border;
        if (st.fill) cell.fill = st.fill;
        if (st.numFmt) cell.numFmt = st.numFmt;
      }
      if (totalRowHeight) totalRow.height = totalRowHeight;
      totalRow.commit();

      const outBuf = await wb.xlsx.writeBuffer();
      const blob = new Blob([outBuf], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const todayStr = new Date().toISOString().slice(0, 10);
      a.download = `04.Shipment_details_${todayStr}.xlsx`;
      a.click();
      URL.revokeObjectURL(url);
      console.log('Exported Shipment details from template:', sourceRows.length, templateDataCount);
    } catch (err) {
      console.error(err);
      alert(isVi ? 'Không thể xuất file 04.Shipment details.' : 'Failed to export 04.Shipment details.');
    }
  };
  const visibleColumns = useMemo(() => {
    return COLUMNS.filter((c) => {
      if (!showInvoiceCols && c.group === 'invoice') return false;
      if (hiddenCols.includes(c.key)) return false;
      return true;
    });
  }, [showInvoiceCols, hiddenCols]);

  // Cố định các cột bên trái đến hết cột Nexus booking (TP#)
  const frozenLeftCols = useMemo(() => {
    const idx = visibleColumns.findIndex((c) => c.key === 'nexus_booking_tp');
    if (idx === -1) return visibleColumns.slice(0, 12);
    return visibleColumns.slice(0, idx + 1);
  }, [visibleColumns]);

  const scrollableCols = useMemo(() => {
    const frozenKeys = new Set(frozenLeftCols.map((c) => c.key));
    return visibleColumns.filter((c) => !frozenKeys.has(c.key));
  }, [visibleColumns, frozenLeftCols]);

  const orderedCols = useMemo(
    () => [...frozenLeftCols, ...scrollableCols],
    [frozenLeftCols, scrollableCols]
  );

  const colWidths = useMemo(() => {
    const map: Record<string, number> = {};
    const EXTRA_PX = 20;
    const CHAR_PX = 6.5;

    for (const c of COLUMNS) {
      let maxDataLen = 0;
      for (const r of rows) {
        const txt = formatCellValue(r[c.key], c);
        if (txt.length > maxDataLen) maxDataLen = txt.length;
      }
      const effectiveLen = maxDataLen > 0 ? maxDataLen : Math.min(c.label.length, 12);
      if (c.key === 'nexus_docs_upload') {
        map[c.key] = 140;
      } else if (c.key === 'pts_status') {
        map[c.key] = 148;
      } else if (c.key === 'shipment_method') {
        map[c.key] = 162;
      } else {
        map[c.key] = Math.round(effectiveLen * CHAR_PX + EXTRA_PX + 24);
      }
    }
    return map;
  }, [rows]);

  const COMPACT_DAY_KEYS = useMemo(
    () => [
      'invoice_no',
      'vendor_booking_no',
      'forwarder_name',
      'forwarder_booking_no',
      'po_number',
      'factory_po_number',
      'color_description',
      'quantity_prs',
      'ctns',
      'nw_kgs',
      'gw_kgs',
      'cbm',
      'destination_country',
      'exit_factory_datetime',
      'place_of_cfs_cy',
      'container_no',
      'seal_no',
      'container_no',
      'seal_no',
    ],
    []
  );

  const displayCols = useMemo(() => {
    if (exitDayTab === 'ALL') return orderedCols;
    const byKey = new Map(COLUMNS.map((col) => [col.key, col]));
    const keep = new Set(COMPACT_DAY_KEYS); return orderedCols.filter((col) => keep.has(col.key as string));
  }, [exitDayTab, orderedCols, COMPACT_DAY_KEYS]);

  // Tọa độ left (px) cộng dồn cho từng cột cố định
  const frozenLeftOffsets = useMemo(() => {
    const map: Record<string, number> = {};
    let acc = 0;
    for (const c of frozenLeftCols) {
      map[c.key] = acc;
      acc += colWidths[c.key] || 0;
    }
    return map;
  }, [frozenLeftCols, colWidths]);

  const getUniqueTokensForCol = (targetKey: keyof LoadPlanRow): { token: string; label: string; count: number }[] => {
    const colDef = COLUMNS.find((c) => c.key === targetKey);
    if (!colDef) return [];

    const baseFiltered = rows.filter((r) => {
      if (poFilterList && poFilterList.length > 0) {
        const rowValues = Object.values(r).map((v) => String(v ?? '').trim().toLowerCase());
        const ok = poFilterList.some((p) => {
          const token = p.trim().toLowerCase();
          if (!token) return false;
          return rowValues.some((val) => val.includes(token));
        });
        if (!ok) return false;
      }
      if (searchText.trim()) {
        const vals = COLUMNS.map((col) => String((r as any)[col.key] ?? ''));
        if (!matchesSearchQuery(searchText, vals)) return false;
      }
      for (const [k, allowed] of Object.entries(columnFilters)) {
        if (k === targetKey) continue;
        if (!allowed || allowed.length === 0) continue;
        const cObj = COLUMNS.find((item) => item.key === k);
        if (!cObj) continue;
        const tok = rawFilterToken(r[cObj.key], cObj);
        if (!allowed.includes(tok)) return false;
      }
      return true;
    });

    const counter = new Map<string, { label: string; count: number }>();
    for (const r of baseFiltered) {
      const tok = String(targetKey) === 'sync_ls'
        ? (() => {
            const fpoKey = String(r.factory_po_number || (r as any).factory_po || (r as any).fpo || r.po_number || '').trim().toUpperCase();
            return fpoKey && syncedLsPos.has(fpoKey) ? 'Yes' : 'No';
          })()
        : (String(targetKey) === 'sync_ls' ? (() => { const fk = String(r.factory_po_number || (r as any).factory_po || (r as any).fpo || r.po_number || '').trim().toUpperCase(); return fk && syncedLsPos.has(fk) ? 'Yes' : 'No'; })() : rawFilterToken(r[targetKey], colDef));
      const label = tok === BLANKS_TOKEN ? '(Trống / Blank)' : tok;
      const cur = counter.get(tok);
      if (cur) cur.count += 1;
      else counter.set(tok, { label, count: 1 });
    }

    return Array.from(counter.entries())
      .map(([token, info]) => ({ token, label: info.label, count: info.count }))
      .sort((a, b) => {
        if (a.token === BLANKS_TOKEN) return 1;
        if (b.token === BLANKS_TOKEN) return -1;
        return a.label.localeCompare(b.label, 'vi', { numeric: true });
      });
  };

  const openColumnFilter = (colKey: keyof LoadPlanRow) => {
    if (openFilterCol === colKey) {
      setOpenFilterCol(null);
      return;
    }
    const items = getUniqueTokensForCol(colKey);
    const active = columnFilters[colKey];
    setOpenFilterCol(colKey);
    setFilterSearchQuery('');
    setDraftSelectedTokens(active && active.length > 0 ? active : items.map((i) => i.token));
  };

  const applyColumnFilter = (colKey: keyof LoadPlanRow) => {
    const allTokens = getUniqueTokensForCol(colKey).map((i) => i.token);
    if (draftSelectedTokens.length === 0 || draftSelectedTokens.length === allTokens.length) {
      setColumnFilters((prev) => {
        const next = { ...prev };
        delete next[colKey];
        return next;
      });
    } else {
      setColumnFilters((prev) => ({ ...prev, [colKey]: draftSelectedTokens }));
    }
    setOpenFilterCol(null);
  };

  const clearSingleColumnFilter = (colKey: keyof LoadPlanRow) => {
    setColumnFilters((prev) => {
      const next = { ...prev };
      delete next[colKey];
      return next;
    });
    if (openFilterCol === colKey) setOpenFilterCol(null);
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



  const filteredRows = useMemo(() => {
    return rows.filter((r) => {
      const isArch = Boolean((r as any).isArchived);
      if (viewMode === 'active' && isArch) return false;
      if (viewMode === 'archived' && !isArch) return false;
      if (poFilterList && poFilterList.length > 0) {
        const rowValues = Object.values(r).map((v) => String(v ?? '').trim().toLowerCase());
        const ok = poFilterList.some((p) => {
          const token = p.trim().toLowerCase();
          if (!token) return false;
          return rowValues.some((val) => val.includes(token));
        });
        if (!ok) return false;
      }
      if (searchText.trim()) {
        const vals = COLUMNS.map((col) => String((r as any)[col.key] ?? ''));
        if (!matchesSearchQuery(searchText, vals)) return false;
      }
      for (const [k, allowed] of Object.entries(columnFilters)) {
        if (!allowed || allowed.length === 0) continue;
        const cObj = COLUMNS.find((item) => item.key === k);
        if (!cObj) continue;
        const tok = rawFilterToken(r[cObj.key], cObj);
        if (!allowed.includes(tok)) return false;
      }
      return true;
    }).sort((a, b) => {
      const invA = String((a as any).invoice_no ?? (a as any).invoice_number ?? '').trim();
      const invB = String((b as any).invoice_no ?? (b as any).invoice_number ?? '').trim();
      if (!invA && !invB) return 0;
      if (!invA) return 1;
      if (!invB) return -1;
      return invB.localeCompare(invA, 'en', { numeric: true, sensitivity: 'base' });
    });
  }, [rows, poFilterList, searchText, columnFilters, viewMode, hiddenCols]);

  const ppFileInputRef = useRef<HTMLInputElement>(null);
  const [ppImportResult, setPpImportResult] = useState<{
    fileName: string;
    total: number;
    matched: number;
    updated: number;
    unmatched: number;
    rows: Array<{
      fpo: string;
      pairs: number;
      ctns: number;
      pp: string;
      status: 'updated' | 'same' | 'unmatched';
      note: string;
    }>;
  } | null>(null);
  const [ppModalFilter, setPpModalFilter] = useState<'all' | 'updated' | 'unmatched'>('all');

  const handleImportPPNo = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    e.target.value = '';

    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const sheetName =
        wb.SheetNames.find((n) => n.trim().toLowerCase().includes('po list')) ||
        wb.SheetNames[0];
      const ws = wb.Sheets[sheetName];
      const rawRows = XLSX.utils.sheet_to_json<Record<string, any>>(ws, { defval: '' });

      if (!rawRows || rawRows.length === 0) {
        alert(isVi ? 'File Excel không có dữ liệu.' : 'Excel file has no data.');
        return;
      }

      // Chuẩn hóa tên cột để tự động nhận diện dù đổi vị trí cột
      const normKey = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, '');
      const findVal = (obj: Record<string, any>, candidates: string[]) => {
        for (const k of Object.keys(obj)) {
          const nk = normKey(k);
          if (candidates.some((cand) => nk === cand || nk.includes(cand))) {
            return obj[k];
          }
        }
        return '';
      };

      const toNum = (v: any) => {
        const s = String(v ?? '').replace(/,/g, '').trim();
        const n = Number(s);
        return Number.isFinite(n) ? n : 0;
      };

      // Tạo map tra cứu theo key: FPO|PAIRS|CTNS
      const ppMap = new Map<string, string>();
      const validFileRows: Array<{ fpo: string; pairs: number; ctns: number; pp: string }> = [];

      for (const r of rawRows) {
        const fpo = String(findVal(r, ['wsvpo', 'factorypo', 'fpo'])).trim().toUpperCase();
        const pairs = toNum(findVal(r, ['pairs', 'qtyprs', 'quantity', 'qty']));
        const ctns = toNum(findVal(r, ['ctns', 'cartons', 'ctn']));
        const pp = String(findVal(r, ['packingplanno', 'packingplannumber', 'ppno', 'ppnumber', 'pp'])).trim();

        if (!fpo || !pp) continue;
        const key = `${fpo}|${pairs}|${ctns}`;
        ppMap.set(key, pp);
        validFileRows.push({ fpo, pairs, ctns, pp });
      }

      if (ppMap.size === 0) {
        alert(
          isVi
            ? 'Không tìm thấy cột hợp lệ (cần: WSV PO, PAIRS, CTNS, PACKING PLAN NO).'
            : 'Valid columns not found (expected: WSV PO, PAIRS, CTNS, PACKING PLAN NO).'
        );
        return;
      }

      let updatedCount = 0;
      let matchedCount = 0;
      const detailMap = new Map<string, { status: 'updated' | 'same' | 'unmatched'; note: string }>();

      // Quét trực tiếp trên toàn bộ rows (gồm cả Active và Archived) trước khi gọi setRows
      const nextRows = rows.map((row: any) => {
        const fpo = String(
          row.factory_po_number ?? row.factory_po ?? row.fpo ?? row.wsv_po ?? ''
        )
          .trim()
          .toUpperCase();
        const pairs = toNum(
          row.quantity_prs ?? row.qty_prs ?? row.quantity ?? row.pairs ?? row.qty ?? row.order_qty ?? row.quantity_prs ?? 0
        );
        const ctns = toNum(
          row.ctns ?? row.cartons ?? row.ctn ?? row.ctns ?? row.qty_ctns ?? 0
        );
        const key = `${fpo}|${pairs}|${ctns}`;
        const tabLabel = row.isArchived ? 'Archived' : 'Active';

        const foundPP = ppMap.get(key);
        if (foundPP) {
          matchedCount++;
          const oldPP = String(row.pp_number ?? '').trim();
          if (oldPP !== foundPP) {
            updatedCount++;
            detailMap.set(key, {
              status: 'updated',
              note: oldPP
                ? `[${tabLabel}] ${oldPP} → ${foundPP}`
                : `[${tabLabel}] Đã điền mới PP#`,
            });
          } else {
            detailMap.set(key, {
              status: 'same',
              note: `[${tabLabel}] Trùng khớp (không đổi)`,
            });
          }
          return recalcRow({ ...row, pp_number: foundPP });
        }
        return row;
      });

      if (updatedCount > 0) {
        setRows(nextRows);
      }

      const detailRows = validFileRows.map((x) => {
        const key = `${x.fpo}|${x.pairs}|${x.ctns}`;
        const info = detailMap.get(key);
        return {
          fpo: x.fpo,
          pairs: x.pairs,
          ctns: x.ctns,
          pp: x.pp,
          status: info?.status ?? 'unmatched',
          note: info?.note ?? 'Không tìm thấy dòng khớp (Active & Archived)',
        };
      });

      const unmatchedCount = detailRows.filter((r) => r.status === 'unmatched').length;

      setPpModalFilter('all');
      setPpImportResult({
        fileName: file.name,
        total: validFileRows.length,
        matched: matchedCount,
        updated: updatedCount,
        unmatched: unmatchedCount,
        rows: detailRows,
      });
    } catch (err) {
      console.error('Import PP No. error:', err);
      alert(isVi ? 'Lỗi khi đọc file Excel PP No.' : 'Error reading PP No. Excel file.');
    }
  };
  const activeFilterCount = useMemo(() => {
    return Object.values(columnFilters).filter((v) => Array.isArray(v) && v.length > 0).length;
  }, [columnFilters]);

  // Tu dong nhay sang tab (Active / Archived) chua ket qua khi tim kiem / loc
  useEffect(() => {
    const q = searchText.trim().toLowerCase();
    const hasPoList = Boolean(poFilterList && poFilterList.length > 0);
    if (!q && !hasPoList) return;
    if (filteredRows.length > 0) return;

    const otherMode = viewMode === 'active' ? 'archived' : 'active';
    const foundInOther = rows.some((r) => {
      const isArch = Boolean((r as any).isArchived);
      if (otherMode === 'active' && isArch) return false;
      if (otherMode === 'archived' && !isArch) return false;

      if (hasPoList && poFilterList) {
        const rowValues = Object.values(r).map((v) => String(v ?? '').trim().toLowerCase());
        const ok = poFilterList.some((p) => {
          const tok = p.trim().toLowerCase();
          return tok && rowValues.some((val) => val.includes(tok));
        });
        if (!ok) return false;
      }

      if (q) {
        const match = Object.values(r).some((v) => String(v ?? '').toLowerCase().includes(q));
        if (!match) return false;
      }

      return true;
    });

    if (foundInOther) {
      setViewMode(otherMode);
    }
  }, [searchText, poFilterList, filteredRows.length, viewMode, rows]);

  const handleSyncToShippingSummary = (targetRows: LoadPlanRow[]) => {
    let existingSummary: Array<{
      factoryPoNumber?: string | null;
      quantityPrs?: number | null;
      invoiceNumber?: string | null;
    }> = [];
    try {
      const raw = window.localStorage.getItem('wsv_shipping_summary_rows_v1');
      if (raw) existingSummary = JSON.parse(raw);
    } catch {
      existingSummary = [];
    }
    return syncInvoicesToShippingSummary(targetRows, existingSummary);
  };

  const commitImportRows = (
    incomingRows: LoadPlanRow[],
    headers: ImportedHeaderInfo[],
    fileName: string
  ) => {
    const normalized = incomingRows.map((r, i) =>
      recalcRow({ ...r, id: r.id || `${r.factory_po_number}-${i}` })
    );
    const makeRowKey = (r: any) => {
      const inv = String(r.invoice_no ?? '').trim().toUpperCase();
      const po = String(r.po_number ?? '').trim().toUpperCase();
      const fpo = String(r.factory_po_number ?? '').trim().toUpperCase();
      if (!inv) return '';
      return `${inv}|${po}|${fpo}`;
    };

    setRows((prev: any[]) => {
      const existingByKey = new Map<string, any>();
      prev.forEach((r) => {
        const key = makeRowKey(r);
        if (key) existingByKey.set(key, r);
      });
      const existingUpdated: any[] = [];
      const brandNew: any[] = [];
      normalized.forEach((nr: any) => {
        const key = makeRowKey(nr);
        if (key && existingByKey.has(key)) {
          const old = existingByKey.get(key);
          const merged: any = { ...old };
          const hasData = (v: any) => v !== undefined && v !== null && String(v).trim() !== '';
          Object.keys(nr).forEach((k) => {
            if (k === 'isArchived' || k === 'archiveReason' || k === 'archivedAt') return;
            // Chỉ lấy từ file import khi trên hệ thống đang trống
            if (!hasData(old[k]) && hasData(nr[k])) {
              merged[k] = nr[k];
            }
          });
          merged.isArchived = old.isArchived;
          merged.archiveReason = old.archiveReason;
          merged.archivedAt = old.archivedAt;
          existingUpdated.push(recalcRow(merged));
        } else {
          brandNew.push({ ...nr, isArchived: false });
        }
      });
      // Giữ các dòng PO cũ đã từng xuất hiện (không có trong file mới) để không mất lịch sử lưu trữ
      const incomingKeys = new Set(
        normalized.map((nr: any) => makeRowKey(nr)).filter(Boolean)
      );
      const retainedOld = prev.filter((r) => {
        const key = makeRowKey(r);
        return key && !incomingKeys.has(key);
      });
      return [...retainedOld, ...existingUpdated, ...brandNew];
    });
    setBaselineHeaders(headers);
    setColumnFilters({});
    setPendingImport(null);
    handleSyncToShippingSummary(normalized);
    setStatusMsg(`Đã nạp ${normalized.length} dòng từ "${fileName}".`);
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    if (rows.length > 0) {
      const shouldExport = window.confirm(
        'Bạn có muốn xuất report Load Plan hiện tại để sao lưu trước khi import file mới không?\n\n- OK (Confirm): Xuất report Load Plan rồi tiếp tục import.\n- Cancel: Bỏ qua xuất report và import trực tiếp.'
      );
      if (shouldExport) {
        exportFinalLoadPlan(rows);
      }
    }
    try {
      const parsed = await parseFinalLoadPlanWithSchema(file, baselineHeaders);
      if (baselineHeaders && parsed.schemaCheck.hasChanges) {
        setPendingImport({
          fileName: file.name,
          sheetName: parsed.sheetName,
          rows: parsed.rows,
          schemaCheck: parsed.schemaCheck,
        });
      } else {
        commitImportRows(parsed.rows, parsed.importedHeaders, file.name);
      }
    } catch (err) {
      setStatusMsg(`Lỗi đọc file Load Plan: ${err instanceof Error ? err.message : String(err)}`);
    }
  };

  const handleApplyPoPaste = () => {
    const tokens = poPasteText
      .split(/[\r\n,;|\t\s]+/)
      .map((s) => s.trim().toLowerCase())
      .filter(Boolean);
    if (tokens.length === 0) {
      setPoFilterList(null);
      setStatusMsg('Đã xóa bộ lọc danh sách PO/Invoice.');
    } else {
      const unique = Array.from(new Set(tokens));
      setPoFilterList(unique);
      setStatusMsg(`Đang lọc theo ${unique.length} mã PO/Invoice.`);
    }
    setShowPasteModal(false);
  };

  const paintSelection = useCallback(() => {
    
    document.querySelectorAll('td[data-row][data-col], th[data-col]').forEach((el) => { el.classList.remove('bg-blue-100', 'bg-sky-100', 'ring-2', 'ring-blue-500', 'ring-inset'); });
const table = tableRef.current;
    if (!table) return;
    const { start, end } = selRef.current;

    const prev = table.querySelectorAll('.cell-range-selected');
    prev.forEach((el) =>
      el.classList.remove('cell-range-selected', 'bg-blue-200/80', 'ring-1', 'ring-inset', 'ring-blue-500')
    );

    if (!start || !end) return;

    const rMin = Math.min(start.r, end.r);
    const rMax = Math.max(start.r, end.r);
    const cMin = Math.min(start.c, end.c);
    const cMax = Math.max(start.c, end.c);

    if (rMin <= -1 && rMax >= -1 && table.tHead?.rows.length) {
      const colOffset = viewMode === 'archived' ? 4 : 1;
      const headerRow = table.tHead.rows[table.tHead.rows.length - 1];
      for (let c = cMin; c <= cMax; c++) {
        const th = headerRow.cells[c + colOffset];
        if (th) {
          th.classList.add('cell-range-selected', 'bg-blue-200/80', 'ring-1', 'ring-inset', 'ring-blue-500');
        }
      }
    }

    const tbody = table.tBodies[0];
    if (!tbody) return;
    for (let r = Math.max(0, rMin); r <= rMax; r++) {
      const row = tbody.rows[r];
      if (!row) continue;
      for (let c = cMin; c <= cMax; c++) {
        const cell = row.cells[c + (viewMode === 'archived' ? 4 : 1)];
        if (cell) {
          cell.classList.add('cell-range-selected', 'bg-blue-200/80', 'ring-1', 'ring-inset', 'ring-blue-500');
        }
      }
    }
  }, [viewMode]);

  const displayRowsRef = useRef<any[]>([]);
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
        const col = displayCols[c];
        hCols.push(col ? col.label : '');
      }
      lines.push(hCols.join('\t'));
    }

    for (let r = Math.max(0, rMin); r <= rMax; r++) {
      const rowData = displayRowsRef.current[r];
      if (!rowData) continue;
      const cols: string[] = [];
      for (let c = cMin; c <= cMax; c++) {
        const col = displayCols[c];
        cols.push(col ? formatCellValue(rowData[col.key], col) : '');
      }
      lines.push(cols.join('\t'));
    }

    try {
      await navigator.clipboard.writeText(lines.join('\n'));
      setStatusMsg(`Đã copy vùng chọn (${rMax - rMin + 1} dòng × ${cMax - cMin + 1} cột).`);
    } catch {
      setStatusMsg('Copy thất bại — vui lòng thử lại.');
    }
  }, [displayCols, orderedCols, viewMode]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      // invoice-modal-open-guard: nếu đang bôi đen text trong modal Invoice thì để trình duyệt copy tự nhiên
      if (document.querySelector('[data-invoice-modal]') || (e.target instanceof HTMLElement && e.target.closest('[data-invoice-modal]'))) return;
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c' && selRef.current.start && selRef.current.end) {
        const tag = (document.activeElement?.tagName || '').toLowerCase();
        if (tag === 'input' || tag === 'textarea') return;
        e.preventDefault();
        copySelectedRange();
      }
      if (e.key === 'Escape') {
        selRef.current = { start: null, end: null };
        setHasSelection(false);
        paintSelection();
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
  }, [copySelectedRange, paintSelection]);

  const handleCellMouseDown = useCallback(
    (r: number, visualC: number, col: ColumnDef, e: React.MouseEvent) => {
      const tag = (e.target as HTMLElement).tagName.toLowerCase();
      if (tag === 'input' || tag === 'button') return;

      setActiveCell({ rowIdx: r, colKey: col.key });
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

  const startEdit = (rowIdx: number, col: ColumnDef) => {
    setActiveCell({ rowIdx, colKey: col.key });
    if (!col.editable || col.lockedKey || !canEditColumn(col.key)) return;
    const r = exitDayTab === 'ALL' ? filteredRows[rowIdx] : displayRows[rowIdx];
    if (!r) return;
    setEditingCell({ rowIdx, key: col.key });
    setEditValue(r[col.key] === null || r[col.key] === undefined ? '' : String(r[col.key]));
  };

  const commitEdit = () => {
    if (!editingCell) return;
    const { rowIdx, key } = editingCell;
    const target = exitDayTab === 'ALL' ? filteredRows[rowIdx] : displayRows[rowIdx];
    const colDef = COLUMNS.find((c) => c.key === key);
    if (!target || !colDef) {
      setEditingCell(null);
      return;
    }

    let nextRows: LoadPlanRow[] = [];
    setRows((prev) => {
      nextRows = prev.map((r) => {
        if (r !== target) return r;
        let parsedVal: unknown = editValue.trim() === '' ? null : editValue.trim();
        if (colDef.type === 'number') {
          const cleaned = editValue.replace(/,/g, '').trim();
          parsedVal =
            cleaned === ''
              ? key === 'quantity_prs' || key === 'unit_price_usd' || key === 'extra_cost_usd'
                ? 0
                : null
              : Number(cleaned);
        }
        const patch: Partial<LoadPlanRow> = { [key]: parsedVal } as Partial<LoadPlanRow>;
        if (key === 'cutoff_time') patch.cfs_cy_cutoff = (parsedVal as string | null);
        if (key === 'cfs_cy_cutoff') {
          patch.cutoff_time = (parsedVal as string | null);
          patch.actual_ship_date = parsedVal ? String(parsedVal).trim().split(/[T\s]/)[0] : null;
        }
        return recalcRow({ ...r, ...patch });
      });
      return nextRows;
    });

    if (key === 'invoice_no' || key === 'quantity_prs') {
      setTimeout(() => handleSyncToShippingSummary(nextRows), 0);
    }
    setEditingCell(null);
  };

  const updateRowFromModal = (rowId: string, col: ColumnDef, rawVal: string) => {
    if (col.key === 'invoice_no' || !canEditColumn(col.key)) return;
    let nextRows: LoadPlanRow[] = [];
    setRows((prev) => {
      nextRows = prev.map((r) => {
        if (r.id !== rowId) return r;
        let parsedVal: unknown = rawVal.trim() === '' ? null : rawVal;
        if (col.type === 'number') {
          const cleaned = rawVal.replace(/,/g, '').trim();
          if (cleaned === '') {
            parsedVal =
              col.key === 'quantity_prs' || col.key === 'unit_price_usd' || col.key === 'extra_cost_usd'
                ? 0
                : null;
          } else {
            const num = Number(cleaned);
            parsedVal = Number.isFinite(num) ? num : r[col.key];
          }
        }
        const patch: Partial<LoadPlanRow> = { [col.key]: parsedVal } as Partial<LoadPlanRow>;
        if (col.key === 'cutoff_time') patch.cfs_cy_cutoff = (parsedVal as string | null);
        if (col.key === 'cfs_cy_cutoff') {
          patch.cutoff_time = (parsedVal as string | null);
          patch.actual_ship_date = parsedVal ? String(parsedVal).trim().split(/[T\s]/)[0] : null;
        }
        return recalcRow({ ...r, ...patch });
      });
      return nextRows;
    });

    if (col.key === 'quantity_prs' || col.key === 'factory_po_number') {
      setTimeout(() => handleSyncToShippingSummary(nextRows), 0);
    }
  };

  // Cập nhật thông tin CHUNG (Shipment) cho toàn bộ PO có cùng số Invoice
  const updateShipmentFieldForInvoice = (invoiceNo: string, col: ColumnDef, rawVal: string) => {
    if (col.key === 'invoice_no' || !canEditColumn(col.key)) return;
    const invKey = String(invoiceNo ?? '').trim();
    if (!invKey) return;

    let nextRows: LoadPlanRow[] = [];
    setRows((prev) => {
      nextRows = prev.map((r) => {
        if (String(r.invoice_no ?? '').trim() !== invKey) return r;
        let parsedVal: unknown = rawVal.trim() === '' ? null : rawVal;
        if (col.type === 'number') {
          const cleaned = rawVal.replace(/,/g, '').trim();
          parsedVal = cleaned === '' ? null : Number(cleaned);
        }
        const patch: Partial<LoadPlanRow> = { [col.key]: parsedVal } as Partial<LoadPlanRow>;
        if (col.key === 'cutoff_time') patch.cfs_cy_cutoff = (parsedVal as string | null);
        if (col.key === 'cfs_cy_cutoff') {
          patch.cutoff_time = (parsedVal as string | null);
          patch.actual_ship_date = parsedVal ? String(parsedVal).trim().split(/[T\s]/)[0] : null;
        }
        return recalcRow({ ...r, ...patch });
      });
      return nextRows;
    });

    if (col.key === 'quantity_prs' || col.key === 'factory_po_number') {
      setTimeout(() => handleSyncToShippingSummary(nextRows), 0);
    }
  };

  // Nút copy toàn bộ thông tin chung từ PO đầu tiên xuống tất cả PO còn lại cùng Invoice
  const copyShipmentInfoToAllPOs = (invoiceNo: string) => {
    const invKey = String(invoiceNo ?? '').trim();
    if (!invKey) return;
    const groupRows = rows.filter((r) => String(r.invoice_no ?? '').trim() === invKey);
    if (groupRows.length <= 1) return;

    const template = groupRows[0];
    setRows((prev) =>
      prev.map((r) => {
        if (String(r.invoice_no ?? '').trim() !== invKey) return r;
        const patched: LoadPlanRow = { ...r };
        for (const c of COLUMNS) {
          if (c.key === 'invoice_no' || PO_SPECIFIC_KEYS.has(c.key)) continue;
          (patched as unknown as Record<string, unknown>)[c.key] = template[c.key];
        }
        return recalcRow(patched);
      })
    );
    setStatusMsg(`Đã đồng bộ thông tin chung lô hàng xuống toàn bộ ${groupRows.length} PO của Invoice ${invKey}.`);
  };

  const openInvoiceSummaryModal = (invoiceNo: string | null) => {
    const inv = String(invoiceNo ?? '').trim();
    if (!inv) return;
    setSelectedInvoiceModalNo(inv);
    setModalZoom(125);
  };

  const modalInvoiceRows = useMemo(() => {
    if (!selectedInvoiceModalNo) return [];
    return rows.filter((r) => String(r.invoice_no ?? '').trim() === selectedInvoiceModalNo);
  }, [rows, selectedInvoiceModalNo]);

  const totals = useMemo(() => {
    let prs = 0, ctns = 0, nw = 0, gw = 0, cbm = 0, fob = 0;
    for (const r of filteredRows) {
      prs += r.quantity_prs || 0;
      ctns += r.ctns || 0;
      nw += r.nw_kgs || 0;
      gw += r.gw_kgs || 0;
      cbm += r.cbm || 0;
      fob += r.total_fob_amount || 0;
    }
    return { prs, ctns, nw, gw, cbm, fob };
  }, [filteredRows]);

  const displayRows = useMemo(() => {
    if (exitDayTab === 'ALL') return filteredRows;
    const targetDay = exit3Days.days.find((d) => d.id === exitDayTab);
    if (!targetDay) return filteredRows;
    const allowedSet = new Set(targetDay.rows);
    const allowedKeys = new Set(
      targetDay.rows.map((r) => `${(r as any).id ?? ''}|${(r as any).invoice_no ?? ''}|${(r as any).factory_po_number ?? ''}|${(r as any).po_number ?? ''}`)
    );
    return filteredRows.filter((r) => {
      if (allowedSet.has(r)) return true;
      const k = `${(r as any).id ?? ''}|${(r as any).invoice_no ?? ''}|${(r as any).factory_po_number ?? ''}|${(r as any).po_number ?? ''}`;
      return allowedKeys.has(k);
    });
  }, [filteredRows, exitDayTab, exit3Days]);
  displayRowsRef.current = displayRows;

  const renderCellContent = (r: LoadPlanRow, col: ColumnDef, rowIdx: number) => {
    if (String(col.key) === 'sync_ls') {
      const fpoKey = String(r.factory_po_number || (r as any).factory_po || (r as any).fpo || r.po_number || '').trim().toUpperCase();
      const isSynced = Boolean(fpoKey && syncedLsPos.has(fpoKey));
      return (
        <button
          type="button"
          onClick={(e) => {
            e.stopPropagation();
            if (!fpoKey) return;
            const next = new Set(syncedLsPos);
            if (isSynced) next.delete(fpoKey);
            else next.add(fpoKey);
            persistSyncedLsPos(next);
          }}
          title={isSynced ? 'Đã Sync LightSpray (bấm để đổi)' : 'Chưa Sync (bấm để đổi)'}
          className={
            isSynced
              ? 'inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-emerald-100 text-emerald-700 border border-emerald-200 hover:bg-emerald-200'
              : 'inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-medium bg-slate-100 text-slate-500 border border-slate-200 hover:bg-slate-200'
          }
        >
          {isSynced ? 'Yes' : 'No'}
        </button>
      );
    }
    const isEditing = editingCell?.rowIdx === rowIdx && editingCell?.key === col.key;
    if (isEditing) {
      if (col.key === 'shipment_status') {
        return (
          <select
            autoFocus
            value={editValue}
            onChange={(e) => {
              const v = e.target.value;
              setEditValue(v);
              const target = exitDayTab === 'ALL' ? filteredRows[rowIdx] : displayRows[rowIdx];
              if (target) {
                const nextRows = rows.map((row) =>
                  row.id === target.id ? { ...row, shipment_status: v } : row
                );
                setRows(nextRows);
                setTimeout(() => handleSyncToShippingSummary(nextRows), 0);
              }
              setEditingCell(null);
            }}
            onBlur={() => setEditingCell(null)}
            onKeyDown={(e) => {
              if (e.key === 'Escape') setEditingCell(null);
            }}
            className="w-full px-1 py-0.5 text-xs bg-white border border-blue-500 rounded text-slate-900 focus:outline-none"
          >
            <option value="">--</option>
            {SHIPMENT_STATUS_OPTIONS.map((opt) => (
              <option key={opt} value={opt}>{opt}</option>
            ))}
          </select>
        );
      }
      return (
        <input
          type="text"
          autoFocus
          value={editValue}
          onChange={(e) => setEditValue(e.target.value)}
          onBlur={commitEdit}
          onKeyDown={(e) => {
            if (e.key === 'Enter') commitEdit();
            if (e.key === 'Escape') setEditingCell(null);
          }}
          className="w-full px-1.5 py-0.5 text-xs bg-white border border-blue-500 rounded text-slate-900 focus:outline-none"
        />
      );
    }

    if (col.key === 'invoice_no') {
      const invStr = r.invoice_no ? String(r.invoice_no) : (r as any).invoice_number ? String((r as any).invoice_number) : '';
      return invStr ? (
        <button
          type="button"
          onClick={(e) => {
            e.stopPropagation();
            setActiveCell({ rowIdx, colKey: col.key });
            openInvoiceSummaryModal(invStr);
          }}
          title="Xem & chỉnh sửa bảng tổng hợp lô hàng theo Invoice (khổ A4 ngang)"
          className="text-blue-700 hover:text-blue-900 underline decoration-blue-400 font-semibold cursor-pointer"
        >
          {invStr}
        </button>
      ) : (
        <span className="text-slate-400">—</span>
      );
    }

    if (col.key === 'vb_status_warning') {
      const st = String(r.vb_status_warning || '');
      const badgeClass =
        st === 'OVERDUE'
          ? 'bg-red-100 text-red-800 border-red-300'
          : st === 'URGENT'
          ? 'bg-orange-100 text-orange-800 border-orange-300'
          : st === 'WARNING'
          ? 'bg-amber-100 text-amber-800 border-amber-300'
          : st === 'BOOKED'
          ? 'bg-emerald-100 text-emerald-800 border-emerald-300'
          : st === 'ON TRACK'
          ? 'bg-sky-100 text-sky-800 border-sky-300'
          : 'text-slate-400';
      return st ? (
        <span className={`inline-block px-2 py-0.5 text-[11px] font-semibold rounded border ${badgeClass}`}>
          {st}
        </span>
      ) : (
        ''
      );
    }

    return formatCellValue(r[col.key], col);
  };

  const renderHeaderCell = (col: ColumnDef, visualIdx: number, isFrozen: boolean) => {
    const isFiltered = Array.isArray(columnFilters[col.key]) && columnFilters[col.key].length > 0;
    const isOpen = openFilterCol === col.key;
    const isActiveCol = activeCell?.colKey === col.key;
    const bgClass = isActiveCol
      ? 'bg-blue-100 text-blue-950'
      : col.group === 'invoice'
      ? 'bg-amber-100 text-slate-900'
      : isFrozen
      ? 'bg-slate-200 text-slate-900'
      : 'bg-slate-100 text-slate-900';

    return (
      <th
        key={col.key}
        style={{
          width: colWidths[col.key],
          minWidth: colWidths[col.key],
          left: isFrozen ? (frozenLeftOffsets[col.key] ?? 0) + 40 : undefined,
        }}
        onMouseDown={(e) => handleCellMouseDown(-1, visualIdx, col, e)}
        onMouseEnter={() => handleCellMouseEnter(-1, visualIdx)}
        className={`border border-slate-300 px-2 py-2 text-xs font-bold align-middle select-none cursor-cell transition-colors ${bgClass} ${
          isFrozen ? 'md:sticky md:z-40 shadow-[1px_0_0_0_#cbd5e1]' : 'relative'
        }`}
      >
        <div className="flex items-center justify-center gap-1 text-center">
          <span className="whitespace-normal leading-tight text-center">{col.label}</span>
          <button
            type="button"
            onClick={(e) => {
              e.stopPropagation();
              openColumnFilter(col.key);
            }}
            title={`Lọc cột ${col.label}`}
            className={`shrink-0 inline-flex items-center justify-center w-5 h-5 rounded border text-[10px] transition ${
              isFiltered
                ? 'bg-blue-600 text-white border-blue-700'
                : 'bg-white/80 text-slate-700 border-slate-300 hover:bg-blue-50'
            }`}
          >
            ▼
          </button>
        </div>

        {isOpen && (
          <div
            ref={filterPopoverRef}
            onClick={(e) => e.stopPropagation()}
            className="absolute left-1/2 -translate-x-1/2 top-full mt-1 z-50 w-64 bg-white border border-slate-300 rounded-lg shadow-xl p-2.5 text-left font-normal text-slate-800"
          >
            <div className="flex items-center justify-between pb-1.5 mb-1.5 border-b border-slate-200">
              <span className="text-[11px] font-bold text-slate-700 truncate">{col.label}</span>
              {isFiltered && (
                <button
                  type="button"
                  onClick={() => clearSingleColumnFilter(col.key)}
                  className="text-[11px] text-rose-600 hover:underline font-medium"
                >
                  Xóa lọc
                </button>
              )}
            </div>

            <input
              type="text"
              value={filterSearchQuery}
              onChange={(e) => setFilterSearchQuery(e.target.value)}
              placeholder="Tìm giá trị..."
              className="w-full px-2 py-1 text-xs border border-slate-300 rounded mb-1.5 focus:outline-none focus:border-blue-500"
            />

            <div className="flex items-center justify-between text-[11px] text-blue-700 mb-1.5">
              <button
                type="button"
                onClick={() => {
                  const visibleTokens = getUniqueTokensForCol(col.key)
                    .filter((i) => i.label.toLowerCase().includes(filterSearchQuery.trim().toLowerCase()))
                    .map((i) => i.token);
                  setDraftSelectedTokens((prev) => Array.from(new Set([...prev, ...visibleTokens])));
                }}
                className="hover:underline font-medium"
              >
                Chọn tất cả
              </button>
              <button
                type="button"
                onClick={() => setDraftSelectedTokens([])}
                className="hover:underline text-slate-600"
              >
                Bỏ chọn
              </button>
            </div>

            <div className="max-h-48 overflow-y-auto space-y-1 pr-0.5 border border-slate-100 rounded p-1 bg-slate-50">
              {getUniqueTokensForCol(col.key)
                .filter((item) =>
                  item.label.toLowerCase().includes(filterSearchQuery.trim().toLowerCase())
                )
                .map((item) => {
                  const checked = draftSelectedTokens.includes(item.token);
                  return (
                    <label
                      key={item.token}
                      className="flex items-center justify-between gap-2 text-xs px-1.5 py-1 rounded hover:bg-white cursor-pointer"
                    >
                      <span className="flex items-center gap-1.5 truncate">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={(e) => {
                            if (e.target.checked) {
                              setDraftSelectedTokens((prev) =>
                                prev.includes(item.token) ? prev : [...prev, item.token]
                              );
                            } else {
                              setDraftSelectedTokens((prev) => prev.filter((t) => t !== item.token));
                            }
                          }}
                          className="rounded border-slate-300 text-blue-600"
                        />
                        <span className="truncate">{item.label}</span>
                      </span>
                      <span className="text-[10px] text-slate-400 shrink-0">{item.count}</span>
                    </label>
                  );
                })}
            </div>

            <div className="flex items-center justify-end gap-1.5 pt-2 mt-1.5 border-t border-slate-200">
              <button
                type="button"
                onClick={() => setOpenFilterCol(null)}
                className="px-2.5 py-1 text-xs rounded border border-slate-300 text-slate-700 hover:bg-slate-100"
              >
                Đóng
              </button>
              <button
                type="button"
                onClick={() => applyColumnFilter(col.key)}
                className="px-2.5 py-1 text-xs rounded bg-blue-600 text-white font-medium hover:bg-blue-700"
              >
                Áp dụng
              </button>
            </div>
          </div>
        )}
      </th>
    );
  };

  return (
    <main className="flex-1 min-w-0 p-4 md:p-6">
      <SyncOverdueBanner title="Cảnh báo Load Plan (Exit Factory)" items={overdueLsItems} />
      <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
        <div>
          <h1 className="text-xl font-bold text-slate-900">Load Plan &amp; Shipment Reports</h1>
          <p className="text-xs text-slate-500">
            {isVi ? 'Click chọn ô để highlight dòng & cột, kéo chuột / Shift+Click để bôi đen vùng ô (kể cả header) và nhấn Ctrl+C để copy.' : 'Click a cell to highlight row & column, drag / Shift+Click to select range (including headers) and press Ctrl+C to copy.'}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls"
            onChange={handleFileChange}
            className="hidden"
          />
          {hasPermission('load_plan', 'create') && (
          <>
          <button
              type="button"
              onClick={() => setShowCreateModal(true)}
              className="inline-flex items-center gap-1.5 px-3 h-7 text-xs font-semibold rounded-lg bg-blue-600 text-white hover:bg-blue-700 shadow-sm transition"
            >
              {isVi ? '+ Tạo Load Plan' : '+ Create New Load Plan'}
            </button>
            <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="px-3 h-7 text-xs font-semibold rounded-lg bg-blue-600 text-white hover:bg-blue-700 shadow-sm inline-flex items-center justify-center"
          >
            Import Final Load Plan (.xlsx)
          </button>
          <input
            ref={ppFileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            className="hidden"
            onChange={handleImportPPNo}
          />
          <button
            type="button"
            onClick={() => ppFileInputRef.current?.click()}
            className="px-3 h-7 text-xs font-semibold rounded-lg bg-emerald-600 text-white hover:bg-emerald-700 shadow-sm inline-flex items-center justify-center"
          >
            Import PP No.
          </button>
          </>
          )}

        {/* Hàng nút Export Dropdown */}
        {(hasPermission('load_plan', 'export') || hasPermission('load_plan', 'export_final') || hasPermission('load_plan', 'export_shipment_report') || hasPermission('load_plan', 'export_shipment_schedule') || hasPermission('load_plan', 'export_weekly_plan') || hasPermission('load_plan', 'export_shipment_details')) && (
          <div className="relative shrink-0">
            <button
              type="button"
              onClick={() => setShowExportMenu((v) => !v)}
              className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700 shadow-xs transition"
            >
              <span>{isVi ? 'Export báo cáo' : 'Export'}</span>
              <span className="text-[10px]">▾</span>
            </button>
            {showExportMenu && (
              <div
                className="absolute right-0 top-full mt-1 w-56 bg-white border border-slate-200 rounded-xl shadow-lg py-1.5 z-40"
                onMouseLeave={() => setShowExportMenu(false)}
              >
                <button
                  type="button"
                  onClick={() => { exportFinalLoadPlan(rows); setShowExportMenu(false); }}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-emerald-50 hover:text-emerald-700 font-medium"
                >
                  Final Load Plan (.xlsx)
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const shippedOnly = rows.filter(
                      (r) => String(r.shipment_status ?? '').trim().toLowerCase() === 'shipped'
                    );
                    exportShipmentReport(shippedOnly);
                    setShowExportMenu(false);
                  }}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-amber-50 hover:text-amber-700 font-medium"
                >
                  01. Shipment report
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const notShipped = rows.filter(
                      (r) => String(r.shipment_status ?? '').trim().toLowerCase() !== 'shipped'
                    );
                    exportShipmentSchedule(notShipped);
                    setShowExportMenu(false);
                  }}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-teal-50 hover:text-teal-700 font-medium"
                >
                  02. Shipment schedule
                </button>
                <button
                  type="button"
                  onClick={() => { exportWeeklyLoadPlan(rows); setShowExportMenu(false); }}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-cyan-50 hover:text-cyan-700 font-medium"
                >
                  03. Weekly loading plan
                </button>
                <button
                  type="button"
                  onClick={handleExportShipmentDetails}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-cyan-50 hover:text-cyan-700 font-normal not-italic border-t border-slate-100"
                >
                  04. Shipment details
                </button>
              </div>
            )}
          </div>
        )}
        </div>
      </div>

      {/* Thanh xuất báo cáo chuẩn template + Bộ lọc tìm kiếm nhanh & Paste PO list */}
      <div className="flex flex-wrap items-center justify-between gap-3 mb-3 p-2.5 bg-white border border-slate-200 rounded-xl shadow-xs">


        <div className="flex flex-wrap items-center gap-1.5 flex-1 min-w-0">
          <button
            type="button"
            onClick={() => {
              setViewMode('active');
              setSelectedIds([]);
            }}
            className={
              'px-3 py-1.5 text-xs font-semibold rounded-lg border transition shrink-0 ' +
              (viewMode === 'active'
                ? 'bg-slate-900 text-white border-slate-900'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50')
            }
          >
            {isVi ? 'Đang theo dõi' : 'Active'} ({activeCount})
          </button>
          <button
            type="button"
            onClick={() => {
              setViewMode('archived');
              setSelectedIds([]);
            }}
            className={
              'px-3 py-1.5 text-xs font-semibold rounded-lg border transition shrink-0 ' +
              (viewMode === 'archived'
                ? 'bg-amber-600 text-white border-amber-600'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50')
            }
          >
            {isVi ? 'Lưu trữ' : 'Archived'} ({archivedCount})
          </button>
          <div className="flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-slate-300 bg-slate-50 text-xs text-slate-700 select-text shrink-0">
            <span className="font-medium text-slate-500">F.code:</span>
            <span className="font-bold text-slate-900 select-all">V0020965</span>
          </div>
          {selectedIds.length > 0 && (
            <div className="flex items-center gap-1.5 shrink-0">
              {viewMode === 'active' ? (
                hasPermission('load_plan', 'archive') ? (
                  <div className="inline-flex items-center gap-1.5">
                    {hasPermission('load_plan', 'bulk_edit') && (
                      <button
                        type="button"
                        onClick={() => setBulkEditOpen(true)}
                        className="px-3 h-7 text-xs font-normal rounded-lg bg-indigo-600 text-white hover:bg-indigo-700 shrink-0 inline-flex items-center justify-center"
                      >
                        {isVi ? `Bulk Edit (${selectedIds.length} dòng)` : `Bulk Edit (${selectedIds.length} rows)`}
                      </button>
                    )}
                    <button
                        type="button"
                        onClick={handleSyncLS}
                        disabled={syncingLS}
                        className="px-3 h-7 text-xs font-medium rounded-lg bg-emerald-600 text-white hover:bg-emerald-700 disabled:opacity-50 shrink-0 inline-flex items-center justify-center"
                      >
                        {syncingLS ? 'Syncing...' : 'SyncLS'}
                      </button>
                      <button
                      type="button"
                      onClick={() => {
                        setArchiveReason('Shipment completed');
                        setArchiveModalOpen(true);
                      }}
                      className="px-3 h-7 text-xs font-normal rounded-lg bg-amber-500 text-slate-950 hover:bg-amber-600 shrink-0 inline-flex items-center justify-center"
                    >
                      {isVi ? `Lưu trữ (${selectedIds.length} dòng)` : `Archive (${selectedIds.length} rows)`}
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setDeleteReason('');
                        setDeleteModalOpen(true);
                      }}
                      className="px-3 h-7 text-xs font-medium rounded-lg bg-rose-600 text-white hover:bg-rose-700 shrink-0 inline-flex items-center justify-center"
                    >
                      {isVi ? `Xóa (${selectedIds.length} dòng)` : `Delete (${selectedIds.length} rows)`}
                    </button>
                  </div>
                ) : null
              ) : (
                hasPermission('load_plan', 'archive') ? (
                  <button
                    type="button"
                    onClick={() => handleRestoreRows(selectedIds)}
                    className="px-3 h-7 text-xs font-semibold rounded-lg bg-emerald-600 text-white hover:bg-emerald-700 shrink-0 inline-flex items-center justify-center"
                  >
                    {isVi ? `Khôi phục đã chọn (${selectedIds.length} dòng)` : `Restore Selected (${selectedIds.length} rows)`}
                  </button>
                ) : null
              )}
            </div>
          )}
          {statusMsg && (
            <div className="flex items-center gap-2 px-2.5 py-1 text-xs rounded-lg bg-blue-50 border border-blue-200 text-blue-900 shrink-0 max-w-[320px]">
              <span className="truncate">{statusMsg}</span>
              <button
                type="button"
                onClick={() => setStatusMsg(null)}
                className="text-blue-600 hover:underline shrink-0"
              >
                ×
              </button>
            </div>
          )}
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <div className="relative">
            <button
              type="button"
              onClick={() => setShowColumnMenu((v) => !v)}
              className="px-3 h-7 text-xs font-medium rounded-lg border border-slate-300 bg-white hover:bg-slate-100 shrink-0 inline-flex items-center justify-center"
            >
              {isVi ? 'Ẩn/Hiện cột' : 'Columns'} ({COLUMNS.length - hiddenCols.length}/{COLUMNS.length})
            </button>
            {showColumnMenu && (
              <div className="absolute right-0 mt-1 z-40 w-72 max-h-80 overflow-y-auto bg-white border border-slate-300 rounded-lg shadow-xl p-2.5">
                <div className="flex items-center justify-between pb-1.5 mb-1.5 border-b border-slate-200 text-xs">
                  <span className="font-semibold">Tùy chọn cột hiển thị</span>
                  <button
                    type="button"
                    onClick={() => setHiddenCols([])}
                    className="text-blue-600 hover:underline"
                  >
                    Hiện tất cả
                  </button>
                </div>
                {COLUMNS.map((col) => {
                  const checked = !hiddenCols.includes(col.key);
                  return (
                    <label key={col.key} className="flex items-center gap-2 text-xs py-0.5 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={(e) => {
                          if (e.target.checked) {
                            setHiddenCols((prev) => prev.filter((k) => k !== col.key));
                          } else {
                            setHiddenCols((prev) => [...prev, col.key]);
                          }
                        }}
                      />
                      <span className="truncate">{col.label}</span>
                    </label>
                  );
                })}
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Banner cảnh báo + Nút thao tác hàng loạt */}
      <div className="mb-2 flex flex-wrap items-center justify-between gap-2 empty:hidden">
        <LoadPlanDeadlineAlert mode="banner" liveLoadPlanRows={rows} />


      </div>

            {bulkEditOpen && hasPermission('load_plan', 'bulk_edit') && (
              <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 p-4">
                <div className="w-full max-w-md rounded-xl bg-white p-5 shadow-xl border border-slate-200">
                  <div className="flex items-center justify-between mb-3">
                    <h3 className="text-sm font-bold text-slate-900">
                      Bulk Edit ({selectedIds.length} dòng đã chọn)
                    </h3>
                    <button
                      type="button"
                      onClick={() => setBulkEditOpen(false)}
                      className="text-slate-400 hover:text-slate-600 text-lg leading-none"
                    >
                      ×
                    </button>
                  </div>
                  <div className="space-y-3">
                    <div>
                      <label className="block text-xs font-semibold text-slate-700 mb-1">
                        Chọn cột cần cập nhật
                      </label>
                      <input
                        type="text"
                        value={bulkEditColSearch}
                        onChange={(e) => {
                          const q = e.target.value;
                          setBulkEditColSearch(q);
                          const ql = q.trim().toLowerCase();
                          if (ql) {
                            const firstMatch = COLUMNS.find(
                              (col) =>
                                col.label.toLowerCase().includes(ql) ||
                                col.key.toLowerCase().includes(ql)
                            );
                            if (firstMatch) setBulkEditField(firstMatch.key);
                          }
                        }}
                        placeholder="Gõ tên cột để tìm nhanh..."
                        className="w-full rounded-lg border border-slate-300 px-3 h-7 text-xs mb-1.5 focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                      <select
                        value={bulkEditField}
                        onChange={(e) => setBulkEditField(e.target.value)}
                        className="w-full rounded-lg border border-slate-300 px-3 h-7 text-xs focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      >
                        {COLUMNS.filter((col) => {
                          const ql = bulkEditColSearch.trim().toLowerCase();
                          if (!ql) return true;
                          return (
                            col.label.toLowerCase().includes(ql) ||
                            col.key.toLowerCase().includes(ql)
                          );
                        }).map((col) => (
                          <option key={col.key} value={col.key}>
                            {col.label}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label className="block text-xs font-semibold text-slate-700 mb-1">
                        Giá trị mới
                      </label>
                      <input
                        type="text"
                        value={bulkEditValue}
                        onChange={(e) => setBulkEditValue(e.target.value)}
                        placeholder="Nhập giá trị mới (để trống nếu muốn xóa trắng)"
                        className="w-full rounded-lg border border-slate-300 px-3 h-7 text-xs focus:outline-none focus:ring-2 focus:ring-indigo-500 inline-flex items-center justify-center"
                      />
                    </div>
                  </div>
                  <div className="mt-4 flex justify-end gap-2">
                    <button
                      type="button"
                      onClick={() => setBulkEditOpen(false)}
                      className="px-3 h-7 rounded-lg border border-slate-300 text-xs hover:bg-slate-50 inline-flex items-center justify-center"
                    >
                      Hủy
                    </button>
                    <button
                      type="button"
                      onClick={handleBulkEdit}
                      className="px-3 h-7 rounded-lg bg-indigo-600 text-white text-xs font-normal not-italic hover:bg-indigo-700 inline-flex items-center justify-center"
                    >
                      Áp dụng cho {selectedIds.length} dòng
                    </button>
                  </div>
                </div>
              </div>
            )}

            {deleteModalOpen && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/60 p-4">
          <div className="w-full max-w-md rounded-xl bg-white p-5 shadow-2xl border-2 border-rose-500">
            <div className="flex items-center gap-2 text-rose-700 mb-2">
              <span className="text-lg leading-none">⚠️</span>
              <h3 className="text-sm font-bold">
                {isVi
                  ? `Cảnh báo: Xóa vĩnh viễn ${selectedIds.length} dòng Load Plan`
                  : `Warning: Permanently delete ${selectedIds.length} Load Plan rows`}
              </h3>
            </div>
            <p className="text-xs text-slate-600 mb-3">
              {isVi
                ? 'Hành động này sẽ xóa các dòng đã chọn khỏi bảng Load Plan và không thể hoàn tác. Vui lòng nhập lý do xóa (bắt buộc) để hệ thống ghi log.'
                : 'This action removes the selected rows from the Load Plan and cannot be undone. Please enter a reason (required) for audit logging.'}
            </p>
            <label className="block text-xs font-semibold text-slate-700 mb-1">
              {isVi ? 'Lý do xóa *' : 'Reason for deletion *'}
            </label>
            <textarea
              value={deleteReason}
              onChange={(e) => setDeleteReason(e.target.value)}
              rows={2}
              placeholder={
                isVi
                  ? 'Ví dụ: Xóa dòng Total bị tạo dư từ Create New Load Plan'
                  : 'e.g., Remove duplicate Total rows created by mistake'
              }
              className="w-full rounded-lg border border-rose-300 px-3 py-1.5 text-sm text-slate-900 focus:border-rose-500 focus:outline-none mb-4"
            />
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => {
                  setDeleteModalOpen(false);
                  setDeleteReason('');
                }}
                className="px-3 h-7 text-xs font-medium rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-50"
              >
                {isVi ? 'Hủy' : 'Cancel'}
              </button>
              <button
                type="button"
                disabled={!deleteReason.trim()}
                onClick={handleConfirmDelete}
                className="px-3 h-7 text-xs font-semibold rounded-lg bg-rose-600 text-white hover:bg-rose-700 disabled:opacity-50 disabled:cursor-not-allowed"
              >
                {isVi ? 'Xác nhận xóa' : 'Confirm Delete'}
              </button>
            </div>
          </div>
        </div>
      )}

      {archiveModalOpen && hasPermission('load_plan', 'archive') && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-md rounded-xl bg-white p-5 shadow-xl border border-slate-200">
            <h3 className="text-sm font-bold text-slate-900 mb-1">
              {isVi ? `Chuyển vào lưu trữ (${selectedIds.length} dòng)` : `Move to Archive (${selectedIds.length} rows)`}
            </h3>
            <p className="text-xs text-slate-600 mb-3">
              {isVi ? 'Nhập lý do lưu trữ (ví dụ: Shipment completed). Các PO này vẫn được tính đầy đủ khi xuất Shipment Report.' : 'Enter archive reason (e.g., Shipment completed). These POs are still included when exporting Shipment Reports.'}
            </p>
            <input
              type="text"
              value={archiveReason}
              onChange={(e) => setArchiveReason(e.target.value)}
              placeholder="Shipment completed"
              className="w-full rounded-lg border border-slate-300 px-3 h-7 text-sm text-slate-900 focus:border-amber-500 focus:outline-none mb-4 inline-flex items-center justify-center"
            />
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setArchiveModalOpen(false)}
                className="px-3 h-7 text-xs font-medium rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-50 inline-flex items-center justify-center"
              >
                Hủy
              </button>
              <button
                type="button"
                onClick={handleConfirmArchive}
                className="px-3 h-7 text-xs font-normal not-italic rounded-lg bg-amber-500 text-slate-950 hover:bg-amber-600 inline-flex items-center justify-center"
              >
                {isVi ? 'Xác nhận lưu trữ' : 'Confirm Archive'}
              </button>
            </div>
          </div>
        </div>
      )}

                  {/* Toolbar Export Dropdown + 4 KPI Strip + Quick-filter Exit Factory (chuẩn ERP/Logistics) */}
      <div className="space-y-2.5 mb-3">

        {/* Dải 4 thẻ KPI mảnh */}
        {(() => {
          const toNum = (v: unknown) => {
            const n = parseFloat(String(v ?? '').replace(/,/g, '').trim());
            return Number.isFinite(n) ? n : 0;
          };
          const calcStats = (list: any[]) => {
            const invSet = new Set<string>();
            const invByOrderType = new Map<string, Set<string>>();
            const prsByOrderType = new Map<string, number>();
            let prs = 0, ctns = 0, cbm = 0, nw = 0, gw = 0;
            for (const row of list) {
              const inv = String(row?.invoice_no ?? row?.invoice_number ?? '').trim();
              const ot = String(row?.order_type ?? '').trim().toUpperCase() || 'OTHER';
              const q = toNum(row?.quantity_prs ?? row?.qty);
              if (inv) {
                invSet.add(inv);
                if (!invByOrderType.has(ot)) invByOrderType.set(ot, new Set<string>());
                invByOrderType.get(ot)!.add(inv);
              }
              prs += q;
              prsByOrderType.set(ot, (prsByOrderType.get(ot) ?? 0) + q);
              ctns += toNum(row?.ctns);
              cbm += toNum(row?.cbm);
              nw += toNum(row?.nw_kgs ?? row?.nw ?? row?.net_weight);
              gw += toNum(row?.gw_kgs ?? row?.gw ?? row?.gross_weight);
            }
            const byOrderType = Array.from(new Set([...invByOrderType.keys(), ...prsByOrderType.keys()]))
              .sort()
              .map((ot) => ({
                ot,
                invoices: invByOrderType.get(ot)?.size ?? 0,
                prs: prsByOrderType.get(ot) ?? 0,
              }));
            return { invoices: invSet.size, prs, ctns, cbm, nw, gw, byOrderType };
          };
          const activeStats =
            exitDayTab === 'ALL'
              ? calcStats(filteredRows)
              : exit3Days.days.find((d) => d.id === exitDayTab) || calcStats(filteredRows);
          return (
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-2.5">
              <div className="bg-white border border-slate-200 border-l-4 border-l-slate-800 rounded-xl px-3.5 py-2.5 shadow-xs">
                <div className="text-[11px] font-medium text-slate-500">
                  {exitDayTab === 'ALL' ? (isVi ? 'Tổng danh sách đang hiển thị' : 'Total Displayed Shipments') : (isVi ? 'Tổng theo ngày đã chọn' : 'Selected Date Total')}
                </div>
                <div className="text-lg font-bold text-slate-900 mt-0.5 tabular-nums">
                  {activeStats.invoices} <span className="text-xs font-normal text-slate-500">{isVi ? 'lô (Invoices)' : 'invoices'}</span>
                </div>
                {Array.isArray((activeStats as any).byOrderType) && (activeStats as any).byOrderType.length > 0 && (
                  <div className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
                    {(activeStats as any).byOrderType.map((x: any) => `${x.ot}: ${x.invoices}`).join(' · ')}
                  </div>
                )}
              </div>
              <div className="bg-white border border-slate-200 border-l-4 border-l-blue-600 rounded-xl px-3.5 py-2.5 shadow-xs">
                <div className="text-[11px] font-medium text-slate-500">
                  {isVi ? 'Total Quantity' : 'Total Quantity'}
                </div>
                <div className="text-lg font-bold text-blue-700 mt-0.5 tabular-nums">
                  {activeStats.prs.toLocaleString('en-US')} <span className="text-xs font-normal text-slate-500">PRS</span>
                </div>
                {Array.isArray((activeStats as any).byOrderType) && (activeStats as any).byOrderType.length > 0 && (
                  <div className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
                    {(activeStats as any).byOrderType.map((x: any) => `${x.ot}: ${x.prs.toLocaleString('en-US')}`).join(' · ')}
                  </div>
                )}
              </div>
              <div className="bg-white border border-slate-200 border-l-4 border-l-slate-400 rounded-xl px-3.5 py-2.5 shadow-xs">
                <div className="text-[11px] font-medium text-slate-500">
                  {isVi ? 'Total CTNS / CBM' : 'Total CTNS / CBM'}
                </div>
                <div className="text-lg font-bold text-slate-900 mt-0.5 tabular-nums">
                  {activeStats.ctns.toLocaleString('en-US')} <span className="text-xs font-normal text-slate-500">CTNS</span> · {activeStats.cbm.toFixed(2)} <span className="text-xs font-normal text-slate-500">CBM</span>
                </div>
              </div>
              <div className="bg-white border border-slate-200 border-l-4 border-l-emerald-600 rounded-xl px-3.5 py-2.5 shadow-xs">
                <div className="text-[11px] font-medium text-slate-500">
                  {isVi ? 'N.W / G.W (kg)' : 'N.W / G.W (kg)'}
                </div>
                <div className="text-base font-bold text-emerald-700 mt-0.5 tabular-nums">
                  <span className="text-xs font-normal text-slate-500">N.W:</span> {Number((activeStats as any).nw ?? 0).toLocaleString('en-US', { maximumFractionDigits: 2 })} <span className="text-xs font-normal text-slate-500">Kgs</span> / <span className="text-xs font-normal text-slate-500">G.W:</span> {activeStats.gw.toLocaleString('en-US', { maximumFractionDigits: 2 })} <span className="text-xs font-normal text-slate-500">Kgs</span>
                </div>
              </div>
            </div>
          );
        })()}

        {/* Hàng lọc nhanh Exit Factory trực tiếp trên bảng chính */}
        <div className="flex flex-wrap items-center justify-between gap-3 pt-0.5">
          <div className="flex items-center gap-1.5 w-full sm:w-[calc(25%-0.5rem)] shrink-0">
            <input
              type="text"
              value={searchText}
              onChange={(e) => setSearchText(e.target.value)}
              placeholder={isVi ? 'Tìm bất kỳ thông tin...' : 'Search...'}
              className="flex-1 min-w-0 px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg focus:outline-none focus:border-blue-500"
            />
            {(searchText.trim() || (poFilterList && poFilterList.length > 0) || activeFilterCount > 0) && (
              <button
                type="button"
                onClick={() => {
                  setSearchText('');
                  setPoFilterList(null);
                  setColumnFilters({});
                  setOpenFilterCol(null);
                }}
                className="px-2 py-1.5 text-xs font-semibold rounded-lg border border-rose-200 bg-rose-50 text-rose-700 hover:bg-rose-100 transition shrink-0"
              >
                Xóa lọc
              </button>
            )}
          </div>
          <div className="flex flex-wrap items-center justify-end gap-2">
          <button
            type="button"
            onClick={() => setExitDayTab('ALL')}
            className={`px-3 py-1 rounded-full text-xs font-semibold border transition ${
              exitDayTab === 'ALL'
                ? 'bg-slate-900 text-white border-slate-900'
                : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
            }`}
          >
            {isVi ? `Tất cả (${filteredRows.length})` : `All (${filteredRows.length})`}
          </button>
          {exit3Days.days.map((d) => (
            <button
              key={d.id}
              type="button"
              onClick={() => setExitDayTab(d.id)}
              className={`px-3 py-1 rounded-full text-xs font-semibold border transition inline-flex items-center gap-1.5 ${
                exitDayTab === d.id
                  ? 'bg-blue-50 text-blue-700 border-blue-400'
                  : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
              }`}
            >
              {exitDayTab === d.id && <span className="w-1.5 h-1.5 rounded-full bg-blue-600" />}
              <span>{(() => { const t = (isVi ? d.titleVi : d.titleEn) || ''; const l = d.label || ''; return t && l && t !== l && !t.includes(l) ? t + ' ' + l : (t || l); })()} ({d.count})</span>
            </button>
          ))}
          </div>
        </div>
      </div>

      {/* Đã ẩn thanh tổng hợp toàn bộ Load Plan */}

      {/* Bảng Load Plan */}
      <div className="bg-white border border-slate-300 rounded-xl shadow-xs overflow-x-auto overflow-y-auto overscroll-x-contain max-h-[68vh] select-none" style={{ WebkitOverflowScrolling: 'touch' }}>
        <table ref={tableRef} className="border-collapse w-max text-xs">
          <thead className="sticky top-0 z-30 select-text">
            <tr className="bg-white text-[11px] font-bold">
              <th className="md:sticky md:left-0 z-40 w-10 min-w-[40px] bg-white px-1 py-1 border-b border-slate-200" />
              {visibleColumns.map((col) => {
                const k = String(col.key);
                const sumKeys: Record<string, number> = {
                  quantity_prs: 0,
                  ctns: 0,
                  nw_kgs: 2,
                  gw_kgs: 2,
                  cbm: 3,
                  total_fob_amount: 2,
                  extra_cost_usd: 2,
                  nexus_invoice_amount: 2,
                };
                if (k in sumKeys) {
                  const total = filteredRows.reduce((acc, row) => {
                    const n = parseFloat(String((row as any)[k] ?? '').replace(/,/g, '').trim());
                    return acc + (Number.isFinite(n) ? n : 0);
                  }, 0);
                  const dec = sumKeys[k];
                  return (
                    <th
                      key={`sub-${k}`}
                      className="bg-white border-b border-slate-200 px-2 py-1 text-right tabular-nums text-blue-700 whitespace-nowrap"
                    >
                      {total.toLocaleString('en-US', {
                        minimumFractionDigits: dec,
                        maximumFractionDigits: dec,
                      })}
                    </th>
                  );
                }
                return (
                  <th
                    key={`sub-${k}`}
                    className="bg-white border-b border-slate-200 px-2 py-1"
                  />
                );
              })}
            </tr>
            <tr>
              <th className="md:sticky md:left-0 z-40 w-10 min-w-[40px] bg-slate-100 border border-slate-300 px-2 py-2 text-center select-none">
                <input
                  type="checkbox"
                  checked={
                    filteredRows.length > 0 &&
                    filteredRows.every((r: any, i: number) => selectedIds.includes(getRowKey(r, i)))
                  }
                  onChange={(e) => {
                    if (e.target.checked) {
                      setSelectedIds(filteredRows.map((r: any, i: number) => getRowKey(r, i)));
                    } else {
                      setSelectedIds([]);
                    }
                  }}
                />
              </th>
              {displayCols.map((col, idx) =>
                renderHeaderCell(col, idx, exitDayTab === 'ALL' && idx < frozenLeftCols.length)
              )}
              {viewMode === 'archived' && (
                <>
                  <th className="min-w-[160px] bg-amber-50 border border-slate-300 px-2 py-2 text-xs font-semibold text-slate-700">
                    {isVi ? 'Lý do lưu trữ' : 'Archive Reason'}
                  </th>
                  <th className="min-w-[140px] bg-amber-50 border border-slate-300 px-2 py-2 text-xs font-semibold text-slate-700">
                    {isVi ? 'Thời gian lưu trữ' : 'Archived At'}
                  </th>
                  <th className="min-w-[90px] bg-amber-50 border border-slate-300 px-2 py-2 text-xs font-semibold text-slate-700 text-center">
                    Thao tác
                  </th>
                </>
              )}
            </tr>
          </thead>
          <tbody>
            {filteredRows.length === 0 ? (
              <tr>
                <td
                  colSpan={visibleColumns.length || 1}
                  className="py-10 text-center text-slate-500 border border-slate-200"
                >
                  Chưa có dữ liệu Load Plan hoặc không có dòng nào khớp bộ lọc.
                </td>
              </tr>
            ) : (
              displayRows.map((r, rIdx) => {
                const isRowActive = activeCell?.rowIdx === rIdx;
                return (
                  <tr key={r.id || `${r.factory_po_number}-${rIdx}`}>
                    <td className="md:sticky md:left-0 z-20 w-10 min-w-[40px] bg-white border border-slate-200 px-2 py-1 text-center select-none">
                      <input
                        type="checkbox"
                        checked={selectedIds.includes(getRowKey(r, rIdx))}
                        onChange={(e) => {
                          const k = getRowKey(r, rIdx);
                          setSelectedIds((prev) =>
                            e.target.checked
                              ? prev.includes(k)
                                ? prev
                                : [...prev, k]
                              : prev.filter((item) => item !== k)
                          );
                        }}
                      />
                    </td>
                    {displayCols.map((col, visualIdx) => {
                      const isFrozen = exitDayTab === 'ALL' && visualIdx < frozenLeftCols.length;
                      const isColActive = activeCell?.colKey === col.key;
                      const isExactCell = isRowActive && isColActive;
                      const alignClass =
                        col.align === 'right'
                          ? 'text-right'
                          : col.align === 'left'
                          ? 'text-left'
                          : 'text-center';
                      const bgClass = isExactCell
                        ? 'bg-blue-200 ring-2 ring-inset ring-blue-600'
                        : isRowActive
                        ? 'bg-blue-100'
                        : isColActive
                        ? 'bg-blue-50'
                        : 'bg-white';
                      return (
                        <td
                          key={col.key}
                          onMouseDown={(e) => handleCellMouseDown(rIdx, visualIdx, col, e)}
                          onMouseEnter={() => handleCellMouseEnter(rIdx, visualIdx)}
                          onDoubleClick={() => startEdit(rIdx, col)}
                          style={{
                            width: colWidths[col.key],
                            minWidth: colWidths[col.key],
                            left: isFrozen ? (frozenLeftOffsets[col.key] ?? 0) + 40 : undefined,
                          }}
                          className={`${isFrozen ? 'md:sticky z-10' : ''} border border-slate-200 px-2 py-1.5 whitespace-nowrap cursor-cell ${alignClass} ${bgClass}`}
                        >
                          {renderCellContent(r, col, rIdx)}
                        </td>
                      );
                    })}
                    {viewMode === 'archived' && (
                      <>
                        <td className="min-w-[160px] bg-amber-50/50 border border-slate-200 px-2 py-1 text-xs text-slate-800">
                          {(r as any).archiveReason || 'Shipment completed'}
                        </td>
                        <td className="min-w-[140px] bg-amber-50/50 border border-slate-200 px-2 py-1 text-xs text-slate-600 whitespace-nowrap">
                          {(r as any).archivedAt || ''}
                        </td>
                        <td className="min-w-[90px] bg-amber-50/50 border border-slate-200 px-2 py-1 text-center">
                          <button
                            type="button"
                            onClick={() => handleRestoreRows([getRowKey(r, rIdx)])}
                            className="px-2 py-0.5 text-[11px] font-semibold rounded bg-emerald-600 text-white hover:bg-emerald-700"
                          >
                            Restore
                          </button>
                        </td>
                      </>
                    )}
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>

      {/* Xác nhận thay đổi cấu trúc cột khi import */}
      {pendingImport && (
        <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl border border-slate-300 shadow-2xl max-w-lg w-full p-5">
            <h2 className="text-base font-bold text-slate-900 mb-2">
              Phát hiện thay đổi cấu trúc cột trong file import
            </h2>
            <p className="text-xs text-slate-600 mb-3">
              File: <strong>{pendingImport.fileName}</strong> (Sheet: {pendingImport.sheetName})
            </p>
            <ul className="list-disc pl-5 space-y-1 text-xs text-amber-900 bg-amber-50 border border-amber-200 rounded-lg p-3 mb-4">
              {pendingImport.schemaCheck.summaryLines.map((line, i) => (
                <li key={i}>{line}</li>
              ))}
            </ul>
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setPendingImport(null)}
                className="px-3 h-7 text-xs rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-100 inline-flex items-center justify-center"
              >
                Hủy import
              </button>
              <button
                type="button"
                onClick={() =>
                  commitImportRows(
                    pendingImport.rows,
                    pendingImport.schemaCheck.importedHeaders,
                    pendingImport.fileName
                  )
                }
                className="px-3 h-7 text-xs font-semibold rounded-lg bg-blue-600 text-white hover:bg-blue-700 inline-flex items-center justify-center"
              >
                Xác nhận vẫn nạp dữ liệu
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Cửa sổ con chi tiết lô hàng (Shipment Info 1 lần + PO Details riêng + auto-reflow khi zoom 50%–500%) */}
      {selectedInvoiceModalNo && (
        <div
          onClick={() => setSelectedInvoiceModalNo(null)}
          className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-2 overflow-hidden"
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="bg-white border border-slate-300 rounded-xl shadow-2xl w-[96vw] max-w-[1460px] h-[94vh] flex flex-col"
          >
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-300 px-5 py-3 bg-slate-50 rounded-t-xl shrink-0">
              <div>
                <div className="text-[11px] uppercase tracking-wider text-slate-500 font-semibold">
                  Bảng tổng hợp lô hàng theo Invoice • Sửa trực tiếp (trừ số Invoice)
                </div>
                <h2 className="text-lg font-bold text-slate-900">
                  Invoice: <span className="text-blue-700">{selectedInvoiceModalNo}</span>{' '}
                  <span className="text-xs font-normal text-slate-500">
                    ({modalInvoiceRows.length} dòng PO)
                  </span>
                </h2>
              </div>

              <div className="flex flex-wrap items-center gap-2 print:hidden">
                <div className="flex items-center gap-1.5 bg-white border border-slate-300 rounded-lg px-2 py-1">
                  <button
                    type="button"
                    onClick={() => setModalZoom((z) => Math.max(50, z - 25))}
                    className="w-6 h-6 rounded border border-slate-200 hover:bg-slate-100 text-sm font-bold leading-none"
                    title="Thu nhỏ"
                  >
                    −
                  </button>
                  <input
                    type="range"
                    min={50}
                    max={500}
                    step={10}
                    value={modalZoom}
                    onChange={(e) => setModalZoom(Number(e.target.value))}
                    className="w-24 accent-blue-600"
                  />
                  <button
                    type="button"
                    onClick={() => setModalZoom((z) => Math.min(500, z + 25))}
                    className="w-6 h-6 rounded border border-slate-200 hover:bg-slate-100 text-sm font-bold leading-none"
                    title="Phóng to (tối đa 500%)"
                  >
                    +
                  </button>
                  <span className="text-xs font-semibold text-slate-700 w-11 text-center">
                    {modalZoom}%
                  </span>
                  <button
                    type="button"
                    onClick={() => setModalZoom(125)}
                    className="px-2 py-0.5 text-xs font-semibold rounded bg-slate-100 hover:bg-slate-200 border border-slate-300 text-slate-800"
                    title="Đưa về kích thước mặc định 100%"
                  >
                    Default
                  </button>
                </div>

                <button
                  type="button"
                  onClick={() => setSelectedInvoiceModalNo(null)}
                  className="px-3 h-7 text-xs font-semibold rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-100 inline-flex items-center justify-center"
                >
                  Hủy
                </button>
                <button
                  type="button"
                  onClick={() => setSelectedInvoiceModalNo(null)}
                  className="px-4 h-7 text-xs font-semibold rounded-lg bg-blue-600 text-white hover:bg-blue-700 inline-flex items-center justify-center"
                >
                  Lưu thay đổi
                </button>
              </div>
            </div>

            <div className="flex-1 overflow-y-auto overflow-x-auto p-3 md:p-4 bg-slate-100/50" style={{ WebkitOverflowScrolling: 'touch' }}>
              {(() => {
                const colsPerRow =
                  modalZoom >= 350
                    ? 1
                    : modalZoom >= 250
                    ? 2
                    : modalZoom >= 180
                    ? 3
                    : modalZoom >= 130
                    ? 4
                    : modalZoom >= 100
                    ? 6
                    : 8;
                const scaleFactor = modalZoom / 100;
                const labelFontSize = `${Math.max(9, Math.round(10 * scaleFactor))}px`;
                const valueFontSize = `${Math.max(10, Math.round(11 * scaleFactor))}px`;
                const headerFontSize = `${Math.max(11, Math.round(12 * scaleFactor))}px`;

                const getShipmentGroupRank = (c: (typeof COLUMNS)[number]) => {
                  // 0. Luôn cố định Invoice number ở góc trên bên trái
                  if (c.key === 'invoice_no') {
                    return 0;
                  }
                  const text = `${c.key} ${c.label}`.toLowerCase();
                  // 1. Nhóm Ngày tháng / Giờ
                  if (
                    c.type === 'date' ||
                    text.includes('date') ||
                    text.includes('time') ||
                    text.includes('etd') ||
                    text.includes('atd') ||
                    text.includes('cut-off') ||
                    text.includes('cut off') ||
                    text.includes('schedule')
                  ) {
                    return 1;
                  }
                  // 4. Nhóm Trạng thái & Ghi chú (check trước để tránh 'docs upload'/'remark' lẫn vào nhóm 2/3)
                  if (
                    text.includes('status') ||
                    text.includes('remark') ||
                    text.includes('reason') ||
                    text.includes('scanning') ||
                    text.includes('docs upload')
                  ) {
                    return 4;
                  }
                  // 2. Nhóm Số / Mã chứng từ / Container
                  if (
                    text.includes('pp#') ||
                    text.includes('pts#') ||
                    text.includes('tp#') ||
                    text.includes('booking#') ||
                    text.includes('b/l') ||
                    text.includes('packing list no') ||
                    text.includes('cont/truck') ||
                    text.includes('seal no') ||
                    text.includes('micro pak')
                  ) {
                    return 2;
                  }
                  // 3. Nhóm Tàu, Chuyến, Địa điểm & Thông tin vận chuyển
                  return 3;
                };
                const sharedCols = COLUMNS.filter((c) => !PO_SPECIFIC_KEYS.has(c.key)).sort(
                  (a, b) => getShipmentGroupRank(a) - getShipmentGroupRank(b)
                );
                const poSpecificCols = COLUMNS.filter((c) => PO_SPECIFIC_KEYS.has(c.key));
                const firstRow = modalInvoiceRows[0];

                return (
                  <div className="space-y-4 w-full min-w-[720px] md:min-w-0">
                    {/* KHU VỰC 1: Thông tin chung của lô hàng (chỉ hiển thị 1 lần, sửa là cập nhật tất cả PO) */}
                    {firstRow && (
                      <div className="bg-white border-2 border-blue-200 rounded-lg p-3 shadow-xs w-full">
                        <div
                          style={{ fontSize: headerFontSize }}
                          className="flex flex-wrap items-center justify-between gap-2 bg-blue-50 px-3 py-2 rounded mb-3 font-bold text-blue-950 border border-blue-200"
                        >
                          <span>
                            Thông tin chung lô hàng (Shipment Info) — Áp dụng cho tất cả {modalInvoiceRows.length} PO
                          </span>
                          {modalInvoiceRows.length > 1 && (
                            <button
                              type="button"
                              onClick={() => copyShipmentInfoToAllPOs(selectedInvoiceModalNo)}
                              className="px-2.5 py-1 text-[11px] font-semibold rounded bg-blue-600 text-white hover:bg-blue-700"
                            >
                              Copy xuống tất cả {modalInvoiceRows.length} PO
                            </button>
                          )}
                        </div>

                        <div
                          style={{
                            display: 'grid',
                            gridTemplateColumns: `repeat(${colsPerRow}, minmax(0, 1fr))`,
                            gap: `${Math.max(6, Math.round(8 * Math.min(scaleFactor, 1.8)))}px`,
                          }}
                        >
                          {sharedCols.flatMap((c, idx) => {
                            const prevGroup = idx > 0 ? getShipmentGroupRank(sharedCols[idx - 1]) : getShipmentGroupRank(c);
                            const currGroup = getShipmentGroupRank(c);
                            const groupBreak =
                              idx > 0 && currGroup !== prevGroup ? (
                                <div
                                  key={`grp-brk-${currGroup}-${c.key}`}
                                  style={{ gridColumn: '1 / -1' }}
                                  className="h-1 border-t border-slate-200/80 my-1"
                                />
                              ) : null;
                            const isInvoiceLocked = c.key === 'invoice_no';
                            const rawVal =
                              firstRow[c.key] === null || firstRow[c.key] === undefined
                                ? ''
                                : String(firstRow[c.key]);
                            return [
                              groupBreak,
                              <div
                                key={c.key}
                                className={`border rounded px-2 py-1.5 flex flex-col justify-between min-w-0 ${
                                  isInvoiceLocked
                                    ? 'border-amber-300 bg-amber-50/70'
                                    : 'border-slate-200 bg-slate-50/40 focus-within:border-blue-500 focus-within:bg-white'
                                }`}
                              >
                                <label
                                  style={{ fontSize: labelFontSize }}
                                  className="text-slate-500 leading-tight truncate"
                                  title={c.label}
                                >
                                  {c.label}
                                  {isInvoiceLocked ? ' (Khóa)' : ''}
                                </label>
                                {c.type === 'datetime' ? (
                                  <DateTime24Picker
                                    value={rawVal}
                                    onChange={(val) =>
                                      updateShipmentFieldForInvoice(selectedInvoiceModalNo, c, val)
                                    }
                                    className="mt-1"
                                  />
                                ) : c.key === 'shipment_status' ? (
                                  <select
                                    disabled={isInvoiceLocked || !canEditColumn(c.key)}
                                    value={String(rawVal ?? '')}
                                    onChange={(e) => updateShipmentFieldForInvoice(selectedInvoiceModalNo, c, e.target.value)}
                                    className="w-full mt-1 px-2 py-1 text-xs border border-slate-300 rounded-md bg-white text-slate-900 font-semibold focus:outline-none focus:ring-1 focus:ring-blue-500 disabled:bg-slate-100 disabled:text-slate-500"
                                  >
                                    <option value="">--</option>
                                    {SHIPMENT_STATUS_OPTIONS.map((opt) => (
                                      <option key={opt} value={opt}>{opt}</option>
                                    ))}
                                  </select>
                                ) : c.type === 'date' ? (
                                  <input
                                    type="date"
                                    disabled={isInvoiceLocked || !canEditColumn(c.key)}
                                    value={rawVal ? rawVal.slice(0, 10) : ''}
                                    style={{ fontSize: valueFontSize }}
                                    onChange={(e) =>
                                      updateShipmentFieldForInvoice(selectedInvoiceModalNo, c, e.target.value)
                                    }
                                    className="w-full font-semibold mt-0.5 bg-white border border-slate-300 rounded px-1.5 py-0.5 text-slate-900 focus:border-blue-500 focus:outline-none"
                                  />
                                ) : (
                                  <input
                                    type="text"
                                    disabled={isInvoiceLocked || !canEditColumn(c.key)}
                                    value={rawVal}
                                    style={{ fontSize: valueFontSize }}
                                    onChange={(e) =>
                                      updateShipmentFieldForInvoice(selectedInvoiceModalNo, c, e.target.value)
                                    }
                                    className={`w-full font-semibold mt-0.5 bg-transparent focus:outline-none ${
                                      isInvoiceLocked
                                        ? 'text-blue-800 cursor-not-allowed'
                                        : 'text-slate-900'
                                    }`}
                                  />
                                )}
                              </div>,
                              isInvoiceLocked ? (
                                <div
                                  key="modal-invoice-totals-strip"
                                  id="modal-invoice-totals-strip"
                                  style={{ gridColumn: '2 / -1' }}
                                  className="grid grid-cols-2 sm:grid-cols-5 gap-2"
                                >
                                  <div className="rounded border border-blue-200 bg-blue-50/70 px-2.5 py-1.5 flex flex-col justify-between">
                                    <div style={{ fontSize: labelFontSize }} className="font-medium text-slate-500">Quantity (prs)</div>
                                    <div className="text-xs font-bold tabular-nums text-slate-900">
                                      {modalInvoiceRows
                                        .reduce((s, r) => s + (Number(r.quantity_prs) || 0), 0)
                                        .toLocaleString('en-US')}
                                    </div>
                                  </div>
                                  <div className="rounded border border-blue-200 bg-blue-50/70 px-2.5 py-1.5 flex flex-col justify-between">
                                    <div style={{ fontSize: labelFontSize }} className="font-medium text-slate-500">CTNS</div>
                                    <div className="text-xs font-bold tabular-nums text-slate-900">
                                      {modalInvoiceRows
                                        .reduce((s, r) => s + (Number(r.ctns) || 0), 0)
                                        .toLocaleString('en-US')}
                                    </div>
                                  </div>
                                  <div className="rounded border border-blue-200 bg-blue-50/70 px-2.5 py-1.5 flex flex-col justify-between">
                                    <div style={{ fontSize: labelFontSize }} className="font-medium text-slate-500">N.W (kgs)</div>
                                    <div className="text-xs font-bold tabular-nums text-slate-900">
                                      {modalInvoiceRows
                                        .reduce((s, r) => s + (Number(r.nw_kgs) || 0), 0)
                                        .toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                                    </div>
                                  </div>
                                  <div className="rounded border border-blue-200 bg-blue-50/70 px-2.5 py-1.5 flex flex-col justify-between">
                                    <div style={{ fontSize: labelFontSize }} className="font-medium text-slate-500">G.W (kgs)</div>
                                    <div className="text-xs font-bold tabular-nums text-slate-900">
                                      {modalInvoiceRows
                                        .reduce((s, r) => s + (Number(r.gw_kgs) || 0), 0)
                                        .toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                                    </div>
                                  </div>
                                  <div className="rounded border border-blue-200 bg-blue-50/70 px-2.5 py-1.5 flex flex-col justify-between">
                                    <div style={{ fontSize: labelFontSize }} className="font-medium text-slate-500">CBM</div>
                                    <div className="text-xs font-bold tabular-nums text-slate-900">
                                      {modalInvoiceRows
                                        .reduce((s, r) => s + (Number(r.cbm) || 0), 0)
                                        .toLocaleString('en-US', { minimumFractionDigits: 3, maximumFractionDigits: 3 })}
                                    </div>
                                  </div>
                                </div>
                              ) : null,
                            ]; })}
                        </div>
                      </div>
                    )}

                    {/* KHU VỰC 2: Thông tin riêng của từng PO */}
                    <div className="space-y-3 w-full">
                      {modalInvoiceRows.map((item, idx) => (
                        <div
                          key={item.id || `${item.factory_po_number}-${idx}`}
                          className="bg-white border border-slate-300 rounded-lg p-3 shadow-xs w-full"
                        >
                          <div
                            style={{ fontSize: headerFontSize }}
                            className="flex flex-wrap items-center justify-between gap-2 bg-slate-100 px-3 py-1.5 rounded mb-2.5 font-bold text-slate-800"
                          >
                            <span>
                              #{idx + 1} • Factory PO: {item.factory_po_number || ''}{' '}
                              {item.po_number ? `(${item.po_number})` : ''}
                            </span>
                            <span>
                              Qty: {item.quantity_prs ? item.quantity_prs.toLocaleString('en-US') : ''} prs • CTNS:{' '}
                              {item.ctns !== null && item.ctns !== undefined ? item.ctns.toLocaleString('en-US') : ''} • CBM:{' '}
                              {item.cbm !== null && item.cbm !== undefined ? item.cbm.toFixed(3) : ''}
                            </span>
                          </div>

                          <div
                            style={{
                              display: 'grid',
                              gridTemplateColumns: `repeat(${colsPerRow}, minmax(0, 1fr))`,
                              gap: `${Math.max(6, Math.round(8 * Math.min(scaleFactor, 1.8)))}px`,
                            }}
                          >
                            {poSpecificCols.map((c) => {
                              const rawVal =
                                item[c.key] === null || item[c.key] === undefined ? '' : String(item[c.key]);
                              return (
                                <div
                                  key={c.key}
                                  className="border border-slate-200 bg-slate-50/40 focus-within:border-blue-500 focus-within:bg-white rounded px-2 py-1.5 flex flex-col justify-between min-w-0"
                                >
                                  <label
                                    style={{ fontSize: labelFontSize }}
                                    className="text-slate-500 leading-tight truncate"
                                    title={c.label}
                                  >
                                    {c.label}
                                  </label>
                                  {c.type === 'datetime' ? (
                                    <DateTime24Picker
                                      value={rawVal}
                                      onChange={(val) => updateRowFromModal(item.id || '', c, val)}
                                      className="mt-1"
                                    />
                                  ) : (
                                    <input
                                      type="text"
                                      value={rawVal}
                                      style={{ fontSize: valueFontSize }}
                                      disabled={!canEditColumn(c.key)} onChange={(e) => updateRowFromModal(item.id || '', c, e.target.value)}
                                      className="w-full font-semibold mt-0.5 bg-transparent text-slate-900 focus:outline-none"
                                    />
                                  )}
                                </div>
                              );
                            })}
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                );
              })()}
            </div>
          </div>
        </div>
      )}

      {/* Modal Dán danh sách PO (giống Shipping Summary) */}
      {showPasteModal && (
        <div
          onClick={() => setShowPasteModal(false)}
          className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4"
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="bg-white rounded-xl shadow-xl max-w-md w-full flex flex-col border border-slate-200"
          >
            <div className="p-4 border-b border-slate-200 flex items-center justify-between">
              <h2 className="font-bold text-base text-slate-900">Paste PO list</h2>
              <button
                type="button"
                onClick={() => setShowPasteModal(false)}
                className="text-slate-400 hover:text-slate-700 text-sm font-bold"
              >
                ✕
              </button>
            </div>
            <div className="p-4 space-y-2">
              <textarea
                rows={8}
                autoFocus
                value={poPasteText}
                onChange={(e) => setPoPasteText(e.target.value)}
                placeholder={'WSV26100138\nWSV26100141\nWSV26100146'}
                className="w-full p-2.5 border border-slate-300 rounded-lg text-sm font-mono focus:outline-none focus:ring-2 focus:ring-indigo-500"
              />
            </div>
            <div className="p-4 border-t border-slate-200 flex items-center justify-between">
              <button
                type="button"
                onClick={() => {
                  setPoPasteText('');
                  setPoFilterList(null);
                  setShowPasteModal(false);
                  setStatusMsg('Đã xóa bộ lọc danh sách PO/Invoice.');
                }}
                className="px-3 h-7 text-sm text-rose-600 hover:bg-rose-50 rounded-lg font-medium inline-flex items-center justify-center"
              >
                Clear
              </button>
              <div className="flex gap-2">
                <button
                  type="button"
                  onClick={() => setShowPasteModal(false)}
                  className="px-4 h-7 rounded-lg border border-slate-300 text-sm hover:bg-slate-50 inline-flex items-center justify-center"
                >
                  Close
                </button>
                <button
                  type="button"
                  onClick={handleApplyPoPaste}
                  className="px-4 h-7 rounded-lg bg-indigo-600 text-white text-sm font-normal not-italic hover:bg-indigo-700 inline-flex items-center justify-center"
                >
                  Apply
                </button>
              </div>
            </div>
          </div>
    </div>
      )}

      <CreateLoadPlanModal
        open={showCreateModal}
        onClose={() => setShowCreateModal(false)}
        existingFactoryPOs={Array.from(
          new Set(
            (rows ?? [])
              .map((r: any) => String(r.wsv_po_number ?? r.factory_po_number ?? '').trim())
              .filter(Boolean)
          )
        )}
        onExportExcel={(genRows: GeneratedLoadPlanRow[]) => { exportGeneratedLoadPlanExcel(genRows); }}
        onApply={(genRows: GeneratedLoadPlanRow[]) => {
          const dataOnlyRows = genRows.filter((r: any) => {
            if (r?.isTotal || r?.is_total || r?.isSubtotal || r?.is_subtotal) return false;
            const eq = String(r?.equip_type ?? '').trim().toUpperCase();
            if (eq.startsWith('TOTAL')) return false;
            return true;
          });
          const mapped = dataOnlyRows.map((r, i) => ({
            ...r,
            id: 'gen-' + Date.now() + '-' + i,
            invoice_no: r.invoice_number || '',
            invoice_number: r.invoice_number || '',
            swed_month: r.swed ? (() => { const d = new Date(r.swed); return isNaN(d.getTime()) ? (r.swed_month || '') : String(d.getMonth() + 1).padStart(2, '0') + '.' + d.getFullYear(); })() : (r.swed_month || ''),
            wsv_po_number: r.factory_po_number,
            ship_window_end_date: r.swed,
            requested_ready_date: r.rtd,
            cargo_ready_date: r.rtd,
            vendor_booking_pts: r.vendor_booking_no,
          }));
          setRows((prev: any[]) => [...prev, ...mapped]);
        }}
        isVi={true}
      />
      {ppImportResult && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div className="bg-white rounded-xl shadow-2xl border border-slate-200 w-full max-w-4xl max-h-[85vh] flex flex-col overflow-hidden">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 bg-slate-50">
              <div>
                <h3 className="text-sm font-semibold text-slate-800">
                  Kết quả Import PP No.
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  File: {ppImportResult.fileName}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setPpImportResult(null)}
                className="px-2.5 h-7 text-xs rounded-md border border-slate-300 bg-white text-slate-600 hover:bg-slate-100"
              >
                Đóng
              </button>
            </div>

            <div className="grid grid-cols-4 gap-3 px-5 py-3.5 border-b border-slate-100">
              <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2">
                <div className="text-[11px] text-slate-500">Tổng dòng file</div>
                <div className="text-lg font-semibold text-slate-800">{ppImportResult.total}</div>
              </div>
              <div className="rounded-lg border border-blue-200 bg-blue-50 px-3 py-2">
                <div className="text-[11px] text-blue-600">Đã khớp</div>
                <div className="text-lg font-semibold text-blue-700">{ppImportResult.matched}</div>
              </div>
              <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2">
                <div className="text-[11px] text-emerald-600">Cập nhật mới</div>
                <div className="text-lg font-semibold text-emerald-700">{ppImportResult.updated}</div>
              </div>
              <div className="rounded-lg border border-amber-200 bg-amber-50 px-3 py-2">
                <div className="text-[11px] text-amber-600">Không khớp</div>
                <div className="text-lg font-semibold text-amber-700">{ppImportResult.unmatched}</div>
              </div>
            </div>

            <div className="flex items-center gap-2 px-5 py-2.5 border-b border-slate-100 bg-white">
              <button
                type="button"
                onClick={() => setPpModalFilter('all')}
                className={`px-3 h-7 text-xs rounded-md border ${
                  ppModalFilter === 'all'
                    ? 'bg-slate-900 text-white border-slate-900'
                    : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                }`}
              >
                Tất cả ({ppImportResult.rows.length})
              </button>
              <button
                type="button"
                onClick={() => setPpModalFilter('updated')}
                className={`px-3 h-7 text-xs rounded-md border ${
                  ppModalFilter === 'updated'
                    ? 'bg-emerald-600 text-white border-emerald-600'
                    : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                }`}
              >
                Đã cập nhật ({ppImportResult.updated})
              </button>
              <button
                type="button"
                onClick={() => setPpModalFilter('unmatched')}
                className={`px-3 h-7 text-xs rounded-md border ${
                  ppModalFilter === 'unmatched'
                    ? 'bg-amber-600 text-white border-amber-600'
                    : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                }`}
              >
                Không khớp ({ppImportResult.unmatched})
              </button>
            </div>

            <div className="flex-1 overflow-auto px-5 py-2">
              <table className="w-full text-xs border-collapse">
                <thead className="sticky top-0 bg-slate-100 text-slate-600">
                  <tr>
                    <th className="text-left px-2.5 py-2 border-b border-slate-200">#</th>
                    <th className="text-left px-2.5 py-2 border-b border-slate-200">WSV PO (FPO)</th>
                    <th className="text-right px-2.5 py-2 border-b border-slate-200">PAIRS</th>
                    <th className="text-right px-2.5 py-2 border-b border-slate-200">CTNS</th>
                    <th className="text-left px-2.5 py-2 border-b border-slate-200">PACKING PLAN NO</th>
                    <th className="text-left px-2.5 py-2 border-b border-slate-200">Trạng thái</th>
                    <th className="text-left px-2.5 py-2 border-b border-slate-200">Ghi chú</th>
                  </tr>
                </thead>
                <tbody>
                  {ppImportResult.rows
                    .filter((r) => {
                      if (ppModalFilter === 'updated') return r.status === 'updated';
                      if (ppModalFilter === 'unmatched') return r.status === 'unmatched';
                      return true;
                    })
                    .map((r, i) => (
                      <tr key={`${r.fpo}-${r.pairs}-${r.ctns}-${i}`} className="border-b border-slate-100 hover:bg-slate-50">
                        <td className="px-2.5 py-1.5 text-slate-400">{i + 1}</td>
                        <td className="px-2.5 py-1.5 font-medium text-slate-800">{r.fpo}</td>
                        <td className="px-2.5 py-1.5 text-right text-slate-700">{r.pairs}</td>
                        <td className="px-2.5 py-1.5 text-right text-slate-700">{r.ctns}</td>
                        <td className="px-2.5 py-1.5 font-mono text-slate-800">{r.pp}</td>
                        <td className="px-2.5 py-1.5">
                          {r.status === 'updated' && (
                            <span className="inline-block px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-700 text-[10px]">
                              Đã cập nhật
                            </span>
                          )}
                          {r.status === 'same' && (
                            <span className="inline-block px-2 py-0.5 rounded-full bg-blue-100 text-blue-700 text-[10px]">
                              Trùng khớp
                            </span>
                          )}
                          {r.status === 'unmatched' && (
                            <span className="inline-block px-2 py-0.5 rounded-full bg-amber-100 text-amber-700 text-[10px]">
                              Không khớp
                            </span>
                          )}
                        </td>
                        <td className="px-2.5 py-1.5 text-slate-500">{r.note}</td>
                      </tr>
                    ))}
                </tbody>
              </table>
            </div>

            <div className="flex justify-end px-5 py-3 border-t border-slate-200 bg-slate-50">
              <button
                type="button"
                onClick={() => setPpImportResult(null)}
                className="px-4 h-7 text-xs rounded-md bg-blue-600 text-white hover:bg-blue-700"
              >
                Xong
              </button>
            </div>
          </div>
                      </div>
      )}
      <SyncModal
        {...lsModal}
        loading={syncingLS}
        autoCloseSec={lsAutoCloseSec}
        onClose={() => setLsModal((prev) => ({ ...prev, open: false }))}
        onConfirm={executeSyncLS}
      />
    </main>
  );
}