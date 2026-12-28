'use client';

import React, { useEffect, useMemo, useState } from 'react';
import Link from 'next/link';
import { useLanguage } from '@/components/LanguageProvider';
import { supabase } from '@/lib/supabase';
import {
  Truck,
  ClipboardList,
  AlertTriangle,
  Calendar as CalendarIcon,
  RefreshCw,
  ArrowRight,
  CheckCircle2,
  PieChart as PieChartIcon,
  X,
} from 'lucide-react';

interface SummaryRow {
  factory_po_number: string;
  po_number: string | null;
  invoice_no: string | null;
  season: string | null;
  buyer_name: string | null;
  po_category?: string | null;
  style_description?: string | null;
  color_description: string | null;
  destination_country: string | null;
  shipment_method: string | null;
  swed_month: string | null;
  ship_window_end_date: string | null;
  quantity_prs: number | null;
  old_swed: string | null;
  updated_at: string | null;
  [key: string]: unknown;
}

interface PackingListRow {
  factory_po_number?: string | null;
  quantity_prs?: number | string | null;
  quantity?: number | string | null;
  status?: string | null;
}

interface LoadPlanItem {
  invoice_no?: string | null;
  nexus_docs_upload?: string | null;
  factory_po_number?: string;
  po_number?: string;  quantity_prs?: number | string;
  quantity_prs?: number | string;
  ctns?: number | string;
  shipment_status?: string;
  status?: string;
  shipment_method?: string;
  method?: string;
  destination_country?: string;
  destination?: string;
  country?: string;
  actual_ship_date?: string;
  cutoff_time?: string;
  exit_factory?: string;
  exit_factory_date?: string;
  ex_factory_date?: string;
  swed_month?: string;
}

const PIE_COLORS = ['#0d9488', '#2563eb', '#f59e0b', '#8b5cf6', '#ec4899', '#64748b'];

function toNum(v: unknown): number {
  if (v === null || v === undefined || v === '') return 0;
  const n = Number(String(v).replace(/,/g, '').trim());
  return Number.isFinite(n) ? n : 0;
}

function extractDateOnly(v: unknown): string {
  const s = String(v ?? '').trim();
  if (!s) return '';
  const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
  if (m) return m[1];
  const d = new Date(s);
  if (!Number.isNaN(d.getTime())) {
    return d.toISOString().slice(0, 10);
  }
  return '';
}

function formatSwed(val: string | null | undefined, endDate?: string | null): string {
  if (endDate) {
    const dt = extractDateOnly(endDate);
    if (dt) {
      const [y, m] = dt.split('-');
      return `${m}.${y}`;
    }
  }
  const s = String(val ?? '').trim();
  if (!s) return 'Khác';
  const m = s.match(/^(\d{4})-(\d{2})/);
  if (m) return `${m[2]}.${m[1]}`;
  return s;
}

function getISOWeek(dateStr: string): string {
  const d = new Date(dateStr + 'T00:00:00');
  if (Number.isNaN(d.getTime())) return 'W--';
  const temp = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  const dayNum = temp.getUTCDay() || 7;
  temp.setUTCDate(temp.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(temp.getUTCFullYear(), 0, 1));
  const weekNo = Math.ceil(((temp.getTime() - yearStart.getTime()) / 86400000 + 1) / 7);
  return `W${weekNo}`;
}

function DonutChart({
  items,
}: {
  items: Array<{ label: string; value: number; pct: number; color_description: string }>;
}) {
  const { locale } = useLanguage();
  const isVi = locale === 'vi';
  const total = items.reduce((s, i) => s + i.value, 0);
  if (total <= 0) {
    return <div className="text-xs text-slate-400 py-8 text-center">{isVi ? 'Chưa có dữ liệu' : 'No data available'}</div>;
  }

  let acc = 0;
  const stops = items.map((it) => {
    const start = (acc / total) * 100;
    acc += it.value;
    const end = (acc / total) * 100;
    return `${it.color_description} ${start.toFixed(1)}% ${end.toFixed(1)}%`;
  });

  return (
    <div className="flex items-center gap-4">
      <div
        className="w-28 h-28 rounded-full relative shrink-0"
        style={{ background: `conic-gradient(${stops.join(', ')})` }}
      >
        <div className="absolute inset-4 bg-white rounded-full flex flex-col items-center justify-center">
          <span className="text-[10px] text-slate-500">Tổng</span>
          <span className="text-xs font-bold text-slate-900">
            {total >= 1000 ? `${Math.round(total / 1000)}k` : total}
          </span>
        </div>
      </div>
      <div className="flex-1 space-y-1.5 min-w-0">
        {items.map((it) => (
          <div key={it.label} className="flex items-center justify-between gap-2 text-[11px]">
            <div className="flex items-center gap-1.5 min-w-0">
              <span
                className="w-2.5 h-2.5 rounded-full shrink-0"
                style={{ backgroundColor: it.color_description }}
              />
              <span className="truncate text-slate-700" title={it.label}>
                {it.label}
              </span>
            </div>
            <span className="font-semibold text-slate-900 shrink-0">{it.pct}%</span>
          </div>
        ))}
      </div>
    </div>
  );
}

export default function DashboardPage() {
  const { locale } = useLanguage();
  const isVi = locale === 'vi';
  const [loading, setLoading] = useState(true);
  const [summaryRows, setSummaryRows] = useState<SummaryRow[]>([]);
  const [lpRows, setLpRows] = useState<LoadPlanItem[]>([]);
  const [plRows, setPlRows] = useState<PackingListRow[]>([]);
  const [showMismatchModal, setShowMismatchModal] = useState(false);
  const [showNexusDocsModal, setShowNexusDocsModal] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const [pieMode, setPieMode] = useState<'buyer' | 'color_description'>('color_description');
  const [distMonth, setDistMonth] = useState<string>('ALL');
  const [selectedDate, setSelectedDate] = useState<string>(''); // Mac dinh de trong -> hien thi 3 ngay tiep theo

  const loadAll = async () => {
    setLoading(true);
    setErrorMsg(null);
    try {
      const [ssRes, plRes, lpRes] = await Promise.all([
        supabase.from('shipping_summary').select('*'),
        supabase.from('packing_lists').select('factory_po_number, quantity_prs, status').eq('status', 'active'),
        supabase.from('load_plan_state').select('rows').eq('id', 'main').maybeSingle(),
      ]);

      const errs: string[] = [];
      if (ssRes.error) errs.push(`shipping_summary: ${ssRes.error.message}`);
      if (plRes.error) errs.push(`packing_lists: ${plRes.error.message}`);
      if (lpRes.error) errs.push(`load_plan_state: ${lpRes.error.message}`);
      if (errs.length > 0) setErrorMsg(errs.join(' | '));

      setSummaryRows((ssRes.data ?? []) as SummaryRow[]);
      setPlRows((plRes.data ?? []) as PackingListRow[]);
      const rawLp = Array.isArray(lpRes.data?.rows) ? (lpRes.data.rows as LoadPlanItem[]) : [];
      setLpRows(rawLp);
    } catch (err: unknown) {
      const e = err as { message?: string } | null;
      setErrorMsg(e?.message || String(err));
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadAll();
  }, []);

  const openRows = useMemo(
    () => summaryRows.filter((r) => r.old_swed !== 'Shipped' && r.old_swed !== 'Cancelled'),
    [summaryRows]
  );

  const shippedRows = useMemo(
    () => summaryRows.filter((r) => r.old_swed === 'Shipped'),
    [summaryRows]
  );

  // Tong don hang hoat dong (chua xuat + da xuat, loai tru Cancelled) cho bang Orders Summary
  const activeSummaryRows = useMemo(
    () => summaryRows.filter((r) => r.old_swed !== 'Cancelled'),
    [summaryRows]
  );

  const totalActiveSummaryQty = useMemo(
    () => activeSummaryRows.reduce((s, r) => s + toNum(r.quantity_prs), 0),
    [activeSummaryRows]
  );

  // 1. Summary bảng ngang đầy đủ (Mùa | Buyer | {isVi ? 'Mô tả mẫu hàng' : 'Style Description'} | Màu sắc | Số lượng)
  const summaryTable = useMemo(() => {
    const map = new Map<
      string,
      { season: string; buyer: string; poCategory: string; style: string; color_description: string; quantity_prs: number }
    >();
    for (const r of activeSummaryRows) {
      const season = String(r.season || '-').trim();
      const buyer = String(r.buyer_name || '-').trim();
      const poCategory = String(r.po_category ?? r['PO Category'] ?? '-').trim();
      const style = String(
        r.style_description ?? r.style_name ?? r.description ?? '-'
      ).trim();
      const color_description = String(r.color_description || '-').trim();
      const key = `${season}||${buyer}||${poCategory}||${style}||${color_description}`;
      const quantity_prs = toNum(r.quantity_prs);
      const prev = map.get(key);
      if (prev) {
        prev.quantity_prs += quantity_prs;
      } else {
        map.set(key, { season, buyer, poCategory, style, color_description, quantity_prs });
      }
    }
    return Array.from(map.values()).sort((a, b) => {
      const aOn = a.buyer.trim().toUpperCase() === 'ON' ? 1 : 0;
      const bOn = b.buyer.trim().toUpperCase() === 'ON' ? 1 : 0;
      if (aOn !== bOn) return bOn - aOn;
      return b.quantity_prs - a.quantity_prs;
    });
  }, [activeSummaryRows]);

  const totalOpenQty = useMemo(
    () => openRows.reduce((s, r) => s + toNum(r.quantity_prs), 0),
    [openRows]
  );
  const currentMonthLabel = useMemo(() => {
    const now = new Date();
    return `${String(now.getMonth() + 1).padStart(2, '0')}.${now.getFullYear()}`;
  }, []);

  const missingInvoiceCount = useMemo(() => {
    return openRows.filter((r) => {
      if ((r.invoice_no || '').trim()) return false;
      const m = formatSwed(r.swed_month, r.ship_window_end_date);
      return m === currentMonthLabel;
    }).length;
  }, [openRows, currentMonthLabel]);

  // 2. Biểu đồ hình tròn theo Khách hàng (Buyer) hoặc theo Màu sắc (Color)
  const pieData = useMemo(() => {
    const map = new Map<string, number>();
    let total = 0;
    for (const r of activeSummaryRows) {
      const q = toNum(r.quantity_prs);
      if (q <= 0) continue;
      total += q;
      const key =
        pieMode === 'buyer'
          ? String(r.buyer_name || 'Khác').trim()
          : String(r.color_description || 'Khác').trim();
      map.set(key, (map.get(key) || 0) + q);
    }
    const sorted = Array.from(map.entries()).sort((a, b) => b[1] - a[1]);
    const top = sorted.slice(0, 5);
    const othersVal = sorted.slice(5).reduce((s, [, v]) => s + v, 0);
    if (othersVal > 0) top.push(['Khác', othersVal]);

    return top.map(([label, value], idx) => ({
      label,
      value,
      pct: total > 0 ? Math.round((value / total) * 100) : 0,
      color_description: PIE_COLORS[idx % PIE_COLORS.length],
    }));
  }, [openRows, pieMode]);

  // 3. Orders Shipped trực quan với biểu đồ cột mini theo tuần
  const totalShippedQty = useMemo(
    () => shippedRows.reduce((s, r) => s + toNum(r.quantity_prs), 0),
    [shippedRows]
  );

  const weeklyShipped = useMemo(() => {
    const weekTotals = new Map<string, number>();
    for (const r of lpRows) {
      const st = String(r.shipment_status ?? r.status ?? '').trim().toLowerCase();
      if (!st.includes('shipped')) continue;
      const dt = extractDateOnly(r.actual_ship_date) || extractDateOnly(r.cutoff_time);
      if (!dt) continue;
      const wk = getISOWeek(dt);
      weekTotals.set(wk, (weekTotals.get(wk) || 0) + toNum(r.quantity_prs ?? r.quantity_prs));
    }
    if (weekTotals.size === 0) {
      for (const r of shippedRows) {
        const dt = extractDateOnly(r.updated_at);
        if (!dt) continue;
        const wk = getISOWeek(dt);
        weekTotals.set(wk, (weekTotals.get(wk) || 0) + toNum(r.quantity_prs));
      }
    }
    const list = Array.from(weekTotals.entries())
      .sort((a, b) => {
        const na = Number(a[0].replace('W', '')) || 0;
        const nb = Number(b[0].replace('W', '')) || 0;
        return na - nb;
      })
      .slice(-4);
    const maxVal = Math.max(1, ...list.map(([, v]) => v));
    return { list, maxVal };
  }, [lpRows, shippedRows]);

  // 4. {isVi ? 'Sản lượng theo tháng xuất hàng' : 'Volume by SWED Month'}
  const getLpDate = (r: LoadPlanItem) =>
    extractDateOnly(r.exit_factory) ||
    extractDateOnly(r.exit_factory_date) ||
    extractDateOnly(r.ex_factory_date) ||
    extractDateOnly(r.cutoff_time) ||
    extractDateOnly(r.actual_ship_date);

  const getLpSwedMonth = (r: LoadPlanItem) => {
    const dt = getLpDate(r);
    return formatSwed(r.swed_month, dt || null);
  };

  const swedMonthsAvailable = useMemo(() => {
    const set = new Set<string>();
    for (const r of lpRows) {
      const m = getLpSwedMonth(r);
      if (/^\d{2}\.\d{4}$/.test(m)) set.add(m);
    }
    return Array.from(set).sort((a, b) => {
      const [ma, ya] = a.split('.');
      const [mb, yb] = b.split('.');
      return `${ya}-${ma}`.localeCompare(`${yb}-${mb}`);
    });
  }, [lpRows]);

  const swedChart = useMemo(() => {
    const map = new Map<string, number>();
    for (const r of activeSummaryRows) {
      const m = formatSwed(r.swed_month, r.ship_window_end_date);
      map.set(m, (map.get(m) || 0) + toNum(r.quantity_prs));
    }
    const now = new Date();
    const list: Array<[string, number]> = [];
    for (let i = 0; i < 6; i++) {
      const d = new Date(now.getFullYear(), now.getMonth() + i, 1);
      const key = `${String(d.getMonth() + 1).padStart(2, '0')}.${d.getFullYear()}`;
      list.push([key, map.get(key) || 0]);
    }
    const maxVal = Math.max(1, ...list.map(([, v]) => v));
    return { list, maxVal };
  }, [openRows]);

  // 5. Phân bổ Destination & Shipment Method (lọc theo tháng + gộp chuẩn hoa/thường)
  const destAndMethod = useMemo(() => {
    const filtered =
      distMonth === 'ALL'
        ? lpRows
        : lpRows.filter((r) => getLpSwedMonth(r) === distMonth);
    const dMap = new Map<string, { label: string; val: number }>();
    const mMap = new Map<string, { label: string; val: number }>();
    let total = 0;

    for (const r of filtered) {
      const q = toNum(r.quantity_prs ?? r.quantity_prs) || 1;
      total += q;
      const dRaw = String(
        r.destination_country ?? r.destination ?? r.country ?? 'Khác'
      ).trim() || 'Khác';
      const dKey = dRaw.toLowerCase();
      const dPrev = dMap.get(dKey);
      if (dPrev) dPrev.val += q;
      else dMap.set(dKey, { label: dRaw, val: q });

      const mRaw = String(r.shipment_method ?? r.method ?? 'Khác').trim() || 'Khác';
      const mKey = mRaw.toLowerCase();
      const mPrev = mMap.get(mKey);
      if (mPrev) mPrev.val += q;
      else mMap.set(mKey, { label: mRaw, val: q });
    }

    const destinations = Array.from(dMap.values())
      .sort((a, b) => b.val - a.val)
      .slice(0, 5)
      .map((item) => ({
        label: item.label,
        pct: total > 0 ? Math.round((item.val / total) * 100) : 0,
      }));
    const methods = Array.from(mMap.values())
      .sort((a, b) => b.val - a.val)
      .slice(0, 5)
      .map((item) => ({
        label: item.label,
        pct: total > 0 ? Math.round((item.val / total) * 100) : 0,
      }));
    return { destinations, methods };
  }, [lpRows, distMonth]);

  // 6b. Cảnh báo nhanh: Invoice đã Shipped nhưng Nexus docs upload khác 'active'
  const nexusDocsAlertList = useMemo(() => {
    const map = new Map<string, { invoiceNo: string; status: string }>();
    for (const r of lpRows) {
      const st = String(r.shipment_status ?? r.status ?? '').trim().toLowerCase();
      if (!st.includes('shipped')) continue;
      const inv = String(r.invoice_no ?? r.invoice_no ?? '').trim();
      if (!inv) continue;
      const rawStatus = String(r.nexus_docs_upload ?? '').trim();
      if (rawStatus.toLowerCase() === 'active') continue;
      const statusLabel = rawStatus || '(Trống)';
      if (!map.has(inv)) {
        map.set(inv, { invoiceNo: inv, status: statusLabel });
      }
    }
    return Array.from(map.values());
  }, [lpRows]);

  // 6. Cảnh báo nhanh: PO Shipped trên LP chưa chuyển SS
  const pendingShippedCount = useMemo(() => {
    const lpShippedSet = new Set<string>();
    for (const r of lpRows) {
      const st = String(r.shipment_status ?? r.status ?? '').trim().toLowerCase();
      if (!st.includes('shipped')) continue;
      const fpo = String(r.factory_po_number ?? '').trim().toLowerCase();
      if (fpo) lpShippedSet.add(fpo);
    }
    return openRows.filter((r) => lpShippedSet.has((r.factory_po_number || '').trim().toLowerCase()))
      .length;
  }, [lpRows, openRows]);

  const mismatchList = useMemo(() => {
    const plMap = new Map<string, number>();
    for (const pl of plRows) {
      const fpo = String(pl.factory_po_number ?? '').trim().toLowerCase();
      if (!fpo) continue;
      const q = toNum(pl.quantity_prs ?? pl.quantity);
      plMap.set(fpo, (plMap.get(fpo) || 0) + q);
    }
    const list: Array<{
      factoryPo: string;
      poNumber: string;
      ssQty: number;
      plQty: number;
      diff: number;
    }> = [];
    for (const r of activeSummaryRows) {
      const fpo = String(r.factory_po_number ?? '').trim();
      const key = fpo.toLowerCase();
      if (!key || !plMap.has(key)) continue;
      const ssQty = toNum(r.quantity_prs);
      const plQty = plMap.get(key) || 0;
      if (ssQty !== plQty) {
        list.push({
          factoryPo: fpo,
          poNumber: String(r.po_number ?? '-'),
          ssQty,
          plQty,
          diff: plQty - ssQty,
        });
      }
    }
    return list.sort((a, b) => Math.abs(b.diff) - Math.abs(a.diff));
  }, [openRows, plRows]);

  // 7. {isVi ? 'Lô hàng cần chú ý' : 'Upcoming Shipments'}: Mặc định hiển thị 3 ngày tiếp theo tính từ hôm nay; chọn ngày thì lọc theo ngày đó

  const next3Dates = useMemo(() => {
    const today = new Date().toISOString().slice(0, 10);
    const allDates = Array.from(
      new Set(lpRows.map((r) => getLpDate(r)).filter(Boolean))
    ).sort();
    const upcoming = allDates.filter((d) => d >= today).slice(0, 3);
    if (upcoming.length > 0) return upcoming;
    return allDates.slice(-3);
  }, [lpRows]);

  const shipmentsToShow = useMemo(() => {
    return lpRows
      .filter((r) => {
        const dt = getLpDate(r);
        if (!dt) return false;
        if (selectedDate) return dt === selectedDate;
        return next3Dates.includes(dt);
      })
      .map((r) => ({
        invoiceNo: String(r.invoice_no ?? '-'),
        poNumber: String(r.po_number ?? '-'),
        factoryPo: String(r.factory_po_number ?? '-'),
        quantity_prs: toNum(r.quantity_prs ?? r.quantity_prs),
        ctns: toNum(r.ctns),
        cutoffDate: getLpDate(r),
        method: String(r.shipment_method ?? '-'),
        status: String(r.shipment_status ?? r.status ?? '').trim(),
      }))
      .sort((a, b) => a.cutoffDate.localeCompare(b.cutoffDate));
  }, [lpRows, selectedDate, next3Dates]);

  return (
    <div className="min-h-screen bg-slate-50 p-5 md:p-6">
      <div className="max-w-[1600px] mx-auto space-y-5">
        {/* Header */}
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <p className="text-xs font-medium text-slate-500">{isVi ? 'Bảng điều khiển / Tổng quan' : 'Dashboard / Overview'}</p>
            <h1 className="text-xl font-bold text-slate-900">
              {isVi ? 'Cổng Xuất Nhập Khẩu WSV - Tổng quan' : 'WSV Shipping Portal - Overview Dashboard'}
            </h1>
          </div>
          <div className="flex items-center gap-2">
            <span className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg border border-slate-200 bg-white text-xs font-medium text-slate-700">
              <CalendarIcon className="w-3.5 h-3.5 text-slate-500" />
              {new Date().toLocaleDateString('en-GB', {
                day: '2-digit',
                month: 'short',
                year: 'numeric',
              })}
            </span>
            <button
              onClick={loadAll}
              disabled={loading}
              className="inline-flex items-center gap-1.5 px-3 h-7 rounded-lg bg-slate-900 text-white text-xs font-normal not-italic hover:bg-slate-800 disabled:opacity-50 cursor-pointer"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${loading ? 'animate-spin' : ''}`} />
              {isVi ? 'Làm mới' : 'Refresh'}
            </button>
          </div>
        </div>

        {errorMsg && (
          <div className="p-3 rounded-lg bg-rose-50 border border-rose-200 text-sm text-rose-700">
            {errorMsg}
          </div>
        )}

        {/* Hàng 1: Summary (rolling box 5 cột) | Biểu đồ tròn Khách hàng/Màu | Orders Shipped (trực quan theo tuần) */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
          {/* Card 1: Summary */}
          <div className="lg:col-span-5 bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex flex-col">
            <div className="flex items-center justify-between mb-2">
              <div className="flex items-center gap-2">
                <ClipboardList className="w-4 h-4 text-blue-600" />
                <h2 className="text-sm font-semibold text-slate-900">{isVi ? 'Tổng hợp đơn hàng' : 'Orders Summary'}</h2>
              </div>
              <span className="text-xs font-semibold text-slate-700">
                {activeSummaryRows.length.toLocaleString()} PO • {totalActiveSummaryQty.toLocaleString()} Pairs
              </span>
            </div>
            <div className="overflow-auto max-h-[210px] border border-slate-100 rounded-lg flex-1">
              <table className="w-full text-[11px] border-collapse">
                <thead className="sticky top-0 bg-slate-50 text-slate-600 z-10">
                  <tr>
                    <th className="px-2 py-1.5 text-left font-semibold whitespace-nowrap">{isVi ? 'Mùa' : 'Season'}</th>
                    <th className="px-2 py-1.5 text-left font-semibold whitespace-nowrap">{isVi ? 'Khách hàng' : 'Buyer'}</th>
                    <th className="px-2 py-1.5 text-left font-semibold whitespace-nowrap">{isVi ? 'Phân loại đơn' : 'PO Category'}</th>
                    <th className="px-2 py-1.5 text-left font-semibold whitespace-nowrap">
                      {isVi ? 'Mô tả mẫu hàng' : 'Style Description'}
                    </th>
                    <th className="px-2 py-1.5 text-left font-semibold whitespace-nowrap">
                      Màu sắc
                    </th>
                    <th className="px-2 py-1.5 text-right font-semibold whitespace-nowrap">
                      Số lượng
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {summaryTable.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="px-2 py-4 text-center text-slate-400">
                        Chưa có dữ liệu
                      </td>
                    </tr>
                  ) : (
                    summaryTable.map((row, idx) => (
                      <tr key={idx} className="hover:bg-slate-50">
                        <td className="px-2 py-1 text-slate-700 whitespace-nowrap">{row.season}</td>
                        <td className="px-2 py-1 text-slate-700 whitespace-nowrap">{row.buyer}</td>
                        <td className="px-2 py-1 text-slate-600 whitespace-nowrap">{row.poCategory}</td>
                        <td
                          className="px-2 py-1 text-slate-600 truncate max-w-[140px]"
                          title={row.style}
                        >
                          {row.style}
                        </td>
                        <td
                          className="px-2 py-1 text-slate-600 truncate max-w-[130px]"
                          title={row.color_description}
                        >
                          {row.color_description}
                        </td>
                        <td className="px-2 py-1 text-right font-medium text-slate-900 whitespace-nowrap">
                          {row.quantity_prs.toLocaleString()} prs
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
            <p className="mt-2 text-[11px] text-slate-500">
              {isVi ? `${summaryTable.length} nhóm hàng • ${missingInvoiceCount} PO thiếu hóa đơn` : `${summaryTable.length} groups • ${missingInvoiceCount} POs missing Invoice`}
            </p>
          </div>

          {/* Card 2: Biểu đồ tròn theo Khách hàng / Màu sắc */}
          <div className="lg:col-span-4 bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex flex-col justify-between">
            <div className="flex items-center justify-between gap-2 mb-3">
              <div className="flex items-center gap-2">
                <PieChartIcon className="w-4 h-4 text-indigo-600" />
                <h2 className="text-sm font-semibold text-slate-900">
                  {isVi ? `Tỷ trọng ${pieMode === 'buyer' ? 'khách hàng' : 'màu sắc'}` : `Share by ${pieMode === 'buyer' ? 'Buyer' : 'Color'}`}
                </h2>
              </div>
              <div className="inline-flex rounded-lg bg-slate-100 p-0.5 text-[11px]">
                <button
                  onClick={() => setPieMode('buyer')}
                  className={`px-2 py-1 rounded-md font-medium cursor-pointer transition ${
                    pieMode === 'buyer'
                      ? 'bg-white text-slate-900 shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Khách hàng
                </button>
                <button
                  onClick={() => setPieMode('color_description')}
                  className={`px-2 py-1 rounded-md font-medium cursor-pointer transition ${
                    pieMode === 'color_description'
                      ? 'bg-white text-slate-900 shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Màu sắc
                </button>
              </div>
            </div>
            <div className="my-auto">
              <DonutChart items={pieData} />
            </div>
          </div>

          {/* Card 3: Orders Shipped trực quan với biểu đồ cột mini theo tuần */}
          <div className="lg:col-span-3 bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex flex-col justify-between">
            <div>
              <div className="flex items-center justify-between mb-1">
                <div className="flex items-center gap-2">
                  <Truck className="w-4 h-4 text-emerald-600" />
                  <h2 className="text-sm font-semibold text-slate-900">{isVi ? 'Đơn hàng đã xuất' : 'Orders Shipped'}</h2>
                </div>
                <span className="text-[11px] font-medium text-emerald-700 bg-emerald-50 px-2 py-0.5 rounded-full">
                  {weeklyShipped.list.length} {isVi ? 'tuần' : 'wks'}
                </span>
              </div>
              <div className="flex items-baseline gap-2">
                <span className="text-2xl font-bold text-slate-900">
                  {shippedRows.length.toLocaleString()} PO
                </span>
                <span className="text-xs font-medium text-slate-600">
                  ({totalShippedQty.toLocaleString()} prs)
                </span>
              </div>
            </div>

            <div className="mt-3 pt-2 border-t border-slate-100">
              {weeklyShipped.list.length === 0 ? (
                <div className="text-xs text-slate-400 text-center py-4">
                  {isVi ? 'Chưa có dữ liệu tuần gần nhất' : 'No recent weekly data'}
                </div>
              ) : (
                <div className="h-24 flex items-end justify-around gap-2">
                  {weeklyShipped.list.map(([wk, quantity_prs]) => {
                    const hPct = Math.max(12, Math.round((quantity_prs / weeklyShipped.maxVal) * 100));
                    return (
                      <div key={wk} className="flex-1 flex flex-col items-center gap-1">
                        <span className="text-[10px] font-semibold text-slate-700">
                          {quantity_prs.toLocaleString()}
                        </span>
                        <div className="w-full max-w-[38px] h-14 bg-slate-100 rounded-t-md flex items-end overflow-hidden">
                          <div
                            className="w-full bg-emerald-500 rounded-t-md transition-all"
                            style={{ height: `${hPct}%` }}
                          />
                        </div>
                        <span className="text-[10px] font-medium text-slate-500">{wk}</span>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          </div>
        </div>

        {/* Hàng 2: Cột trái 1/2 gồm 3 khung xếp dọc | Cột phải 1/2 là {isVi ? 'Lô hàng cần chú ý' : 'Upcoming Shipments'} cao bằng 3 khung trái */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-stretch">
          {/* Cột trái (1/2): Hàng trên chia đôi (SWED Month + Cảnh báo), hàng dưới là Phân bổ Destination & Shipment Method */}
          <div className="lg:col-span-6 flex flex-col gap-4">
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4 items-stretch">
              {/* 1. {isVi ? 'Sản lượng theo tháng xuất hàng' : 'Volume by SWED Month'} */}
              <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex flex-col justify-between min-w-0">
                <h2 className="text-sm font-semibold text-slate-900 mb-3 truncate">
                  {isVi ? 'Sản lượng theo tháng xuất hàng' : 'Volume by SWED Month'}
                </h2>
                <div className="h-40 flex items-end justify-around gap-1.5 px-1">
                  {swedChart.list.length === 0 ? (
                    <div className="text-xs text-slate-400 self-center">
                      {isVi ? 'Chưa có dữ liệu tháng xuất hàng' : 'No SWED Month data'}
                    </div>
                  ) : (
                    swedChart.list.map(([month, val]) => {
                      const hPct = Math.max(8, Math.round((val / swedChart.maxVal) * 100));
                      const label = val >= 1000 ? `${Math.round(val / 1000)}k` : String(val);
                      return (
                        <div key={month} className="flex-1 flex flex-col items-center gap-1 min-w-0">
                          <span className="text-[11px] font-semibold text-slate-700">{label}</span>
                          <div className="w-full max-w-[44px] bg-slate-100 rounded-t-md h-28 flex items-end overflow-hidden">
                            <div
                              className="w-full bg-teal-600 rounded-t-md transition-all"
                              style={{ height: `${hPct}%` }}
                            />
                          </div>
                          <span className="text-[10px] text-slate-500 truncate w-full text-center">
                            {month}
                          </span>
                        </div>
                      );
                    })
                  )}
                </div>
              </div>

              {/* 2. Cảnh báo & Cần xử lý nhanh */}
              <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex flex-col justify-start gap-2.5 min-w-0">
                <div className="flex items-center gap-1.5">
                  <AlertTriangle className="w-4 h-4 text-amber-500 shrink-0" />
                  <h2 className="text-sm font-semibold text-slate-900 truncate">
                    {isVi ? 'Cảnh báo & Cần xử lý nhanh' : 'Alerts & Quick Actions'}
                  </h2>
                </div>

                <div className="flex flex-col gap-2 flex-1 justify-start">
                  {pendingShippedCount > 0 && (
                    <div className="flex items-center justify-between gap-2 p-2.5 rounded-lg bg-amber-50 border border-amber-200">
                      <span className="text-[11px] font-medium text-amber-900 leading-snug">
                        {isVi ? `${pendingShippedCount} PO đã xuất trên kế hoạch đóng hàng chưa đồng bộ` : `${pendingShippedCount} POs marked Shipped on Load Plan not synced to SS`}
                      </span>
                      <Link
                        href="/"
                        className="inline-flex items-center gap-1 px-2 py-1 rounded-md bg-emerald-600 text-white text-[11px] font-medium hover:bg-emerald-700 whitespace-nowrap shrink-0"
                        title="Về trang Shipping Summary và bấm Sync Shipped"
                      >
                        Sync
                        <ArrowRight className="w-3 h-3" />
                      </Link>
                    </div>
                  )}

                  {mismatchList.length > 0 && (
                    <div className="flex items-center justify-between gap-2 p-2.5 rounded-lg bg-rose-50 border border-rose-200">
                      <span className="text-[11px] font-medium text-rose-900 leading-snug">
                        {isVi ? `${mismatchList.length} PO lệch số lượng giữa tổng hợp và phiếu đóng gói` : `${mismatchList.length} POs with quantity mismatch (SS vs PL)`}
                      </span>
                      <button
                        onClick={() => setShowMismatchModal(true)}
                        className="px-2 py-1 rounded-md bg-white border border-rose-300 text-rose-700 text-[11px] font-medium hover:bg-rose-100 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        {isVi ? 'Xem & xử lý' : 'Review'}
                      </button>
                    </div>
                  )}

                  {missingInvoiceCount > 0 && (
                    <div className="flex items-center justify-between gap-2 p-2.5 rounded-lg bg-slate-50 border border-slate-200">
                      <span className="text-[11px] font-medium text-slate-700 leading-snug">
                        {isVi ? `${missingInvoiceCount} PO tháng ${currentMonthLabel} thiếu hóa đơn` : `${missingInvoiceCount} POs in ${currentMonthLabel} missing Invoice`}
                      </span>
                      <Link
                        href="/"
                        className="px-2 py-1 rounded-md bg-white border border-slate-300 text-slate-700 text-[11px] font-medium hover:bg-slate-100 whitespace-nowrap shrink-0"
                        title="Về trang Shipping Summary để cập nhật Invoice"
                      >
                        Cập nhật
                      </Link>
                    </div>
                  )}

                  {nexusDocsAlertList.length > 0 && (
                    <div className="flex items-center justify-between gap-2 p-2.5 rounded-lg bg-indigo-50 border border-indigo-200">
                      <span className="text-[11px] font-medium text-indigo-900 leading-snug">
                        {isVi ? `${nexusDocsAlertList.length} hóa đơn chưa hoàn tất tải chứng từ Nexus` : `${nexusDocsAlertList.length} Invoices with Nexus docs upload not Active`}
                      </span>
                      <button
                        type="button"
                        onClick={() => setShowNexusDocsModal(true)}
                        className="px-2 py-1 rounded-md bg-white border border-indigo-300 text-indigo-700 text-[11px] font-medium hover:bg-indigo-100 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        {isVi ? 'Xem & xử lý' : 'Review'}
                      </button>
                    </div>
                  )}

                  {pendingShippedCount === 0 &&
                    mismatchList.length === 0 &&
                    missingInvoiceCount === 0 &&
                    nexusDocsAlertList.length === 0 && (
                      <div className="flex items-center gap-2 p-3 rounded-lg bg-emerald-50 border border-emerald-200 text-xs font-medium text-emerald-800">
                        <CheckCircle2 className="w-4 h-4 shrink-0" />
                        {isVi ? 'Không có cảnh báo nào cần xử lý.' : 'No alerts requiring action.'}
                      </div>
                    )}
                </div>
              </div>
            </div>

            {/* 3. Phân bổ Destination & Shipment Method */}
            <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
              <div className="flex items-center justify-between gap-2 mb-4">
                <h2 className="text-sm font-semibold text-slate-900">
                  {isVi ? 'Phân bổ điểm đến & phương thức vận chuyển' : 'Destination & Shipment Method Distribution'}
                </h2>
                <select
                  value={distMonth}
                  onChange={(e) => setDistMonth(e.target.value)}
                  className="text-xs font-medium border border-slate-300 rounded-md px-2 py-1 bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-teal-500"
                >
                  <option value="ALL">{isVi ? 'Tất cả các tháng' : 'All months'}</option>
                  {swedMonthsAvailable.map((m) => (
                    <option key={m} value={m}>
                      {m}
                    </option>
                  ))}
                </select>
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div className="space-y-2">
                  <p className="text-[11px] font-semibold text-slate-500 uppercase">{isVi ? 'Điểm đến' : 'Destination'}</p>
                  {destAndMethod.destinations.length === 0 ? (
                    <p className="text-xs text-slate-400">{isVi ? 'Chưa có dữ liệu' : 'No data available'}</p>
                  ) : (
                    destAndMethod.destinations.map((d) => (
                      <div key={d.label} className="space-y-1">
                        <div className="flex justify-between text-xs text-slate-700">
                          <span className="truncate">{d.label}</span>
                          <span className="font-semibold">{d.pct}%</span>
                        </div>
                        <div className="h-2 bg-slate-100 rounded-full overflow-hidden">
                          <div
                            className="h-full bg-blue-500 rounded-full"
                            style={{ width: `${d.pct}%` }}
                          />
                        </div>
                      </div>
                    ))
                  )}
                </div>
                <div className="space-y-2">
                  <p className="text-[11px] font-semibold text-slate-500 uppercase">
                    Shipment Method
                  </p>
                  {destAndMethod.methods.length === 0 ? (
                    <p className="text-xs text-slate-400">{isVi ? 'Chưa có dữ liệu' : 'No data available'}</p>
                  ) : (
                    destAndMethod.methods.map((m) => (
                      <div key={m.label} className="space-y-1">
                        <div className="flex justify-between text-xs text-slate-700">
                          <span className="truncate">{m.label}</span>
                          <span className="font-semibold">{m.pct}%</span>
                        </div>
                        <div className="h-2 bg-slate-100 rounded-full overflow-hidden">
                          <div
                            className="h-full bg-teal-500 rounded-full"
                            style={{ width: `${m.pct}%` }}
                          />
                        </div>
                      </div>
                    ))
                  )}
                </div>
              </div>
            </div>
          </div>
          {/* Cột phải (1/2): {isVi ? 'Lô hàng cần chú ý' : 'Upcoming Shipments'} cao bằng 3 khung trái */}
          <div className="lg:col-span-6 bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex flex-col min-h-0">
            <div className="flex flex-wrap items-center justify-between gap-2 mb-3 shrink-0">
              <div>
                <h2 className="text-sm font-semibold text-slate-900">{isVi ? 'Lô hàng cần chú ý' : 'Upcoming Shipments'}</h2>
                <p className="text-[11px] text-slate-500">
                  {selectedDate
                    ? isVi ? `Đang lọc theo ngày: ${selectedDate}` : `Filtered by date: ${selectedDate}`
                    : next3Dates.length > 0
                    ? isVi ? 'Hiển thị 3 ngày gần nhất' : 'Showing next 3 dates'
                    : isVi ? 'Chưa có ngày xuất trong kế hoạch đóng hàng' : 'No exit dates in Load Plan'}
                </p>
              </div>
              <div className="flex items-center gap-2">
                <CalendarIcon className="w-4 h-4 text-slate-500" />
                <input
                  type="date"
                  value={selectedDate}
                  onChange={(e) => setSelectedDate(e.target.value)}
                  className="px-2.5 py-1 text-xs border border-slate-300 rounded-md bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-teal-500"
                />
                {selectedDate && (
                  <button
                    onClick={() => setSelectedDate('')}
                    className="inline-flex items-center gap-1 px-2 py-1 text-xs font-medium text-slate-600 bg-slate-100 hover:bg-slate-200 rounded-md cursor-pointer"
                    title="Xóa lọc ngày"
                  >
                    <X className="w-3 h-3" />
                    {isVi ? 'Xóa lọc' : 'Clear'}
                  </button>
                )}
              </div>
            </div>

            <div className="overflow-y-auto overflow-x-auto border border-slate-100 rounded-lg flex-1 min-h-0">
              <table className="w-full text-xs border-collapse">
                <thead className="sticky top-0 z-10 bg-slate-50 text-slate-600 shadow-sm">
                  <tr>
                    <th className="px-2.5 py-2 text-left font-semibold whitespace-nowrap">
                      Invoice No
                    </th>
                    <th className="px-2.5 py-2 text-left font-semibold whitespace-nowrap">
                      PO Number
                    </th>
                    <th className="px-2.5 py-2 text-left font-semibold whitespace-nowrap">
                      Factory PO
                    </th>
                    <th className="px-2.5 py-2 text-right font-semibold whitespace-nowrap">
                      Quantity
                    </th>
                    <th className="px-2.5 py-2 text-right font-semibold whitespace-nowrap">{isVi ? 'Số thùng' : 'CTNS'}</th>
                    <th className="px-2.5 py-2 text-center font-semibold whitespace-nowrap">
                      Exit Factory
                    </th>
                    <th className="px-2.5 py-2 text-left font-semibold whitespace-nowrap">
                      Shipment Method
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {shipmentsToShow.length === 0 ? (
                    <tr>
                      <td colSpan={7} className="px-3 py-6 text-center text-slate-400">
                        {selectedDate
                          ? `Không có shipment nào trong ngày ${selectedDate}.`
                          : 'Không có shipment nào trong 3 ngày tiếp theo.'}
                      </td>
                    </tr>
                  ) : (
                    shipmentsToShow.map((s, idx) => (
                      <tr key={`${s.factoryPo}-${idx}`} className="hover:bg-slate-50">
                        <td className="px-2.5 py-2 text-slate-700 whitespace-nowrap">
                          {s.invoiceNo}
                        </td>
                        <td className="px-2.5 py-2 text-slate-700 whitespace-nowrap">
                          {s.poNumber}
                        </td>
                        <td className="px-2.5 py-2 font-medium text-slate-900 whitespace-nowrap">
                          {s.factoryPo}
                        </td>
                        <td className="px-2.5 py-2 text-right whitespace-nowrap">
                          {s.quantity_prs.toLocaleString()} prs
                        </td>
                        <td className="px-2.5 py-2 text-right whitespace-nowrap">
                          {s.ctns.toLocaleString()}
                        </td>
                        <td className="px-2.5 py-2 text-center whitespace-nowrap">
                          {s.cutoffDate}
                        </td>
                        <td className="px-2.5 py-2 text-slate-700 whitespace-nowrap flex items-center gap-1">
                          {s.status.toLowerCase().includes('shipped') && (
                            <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500" />
                          )}
                          {s.method}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
      {showNexusDocsModal && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
          onClick={() => setShowNexusDocsModal(false)}
        >
          <div
            className="w-full max-w-lg rounded-xl bg-white shadow-xl border border-slate-200 overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-5 py-3.5 bg-indigo-50 border-b border-indigo-100 flex items-center justify-between">
              <h3 className="text-sm font-bold text-indigo-950">
                Nexus docs upload chưa Active ({nexusDocsAlertList.length} Invoice)
              </h3>
              <button
                type="button"
                onClick={() => setShowNexusDocsModal(false)}
                className="text-xs text-slate-500 hover:text-slate-800 cursor-pointer"
              >
                Đóng
              </button>
            </div>
            <div className="max-h-96 overflow-y-auto p-4">
              <table className="w-full text-xs border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 text-left text-slate-500">
                    <th className="py-2 pr-3 font-semibold">Invoice Number</th>
                    <th className="py-2 font-semibold">Nexus docs upload</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {nexusDocsAlertList.map((item) => (
                    <tr key={item.invoiceNo} className="hover:bg-slate-50">
                      <td className="py-2 pr-3 font-medium text-slate-900">{item.invoiceNo}</td>
                      <td className="py-2">
                        <span className="inline-flex px-2 py-0.5 rounded-full text-[11px] font-medium bg-amber-50 text-amber-800 border border-amber-200">
                          {item.status}
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-100 flex justify-end gap-2">
              <Link
                href="/load-plan"
                className="px-3 h-7 rounded-lg bg-indigo-600 text-white text-xs font-medium hover:bg-indigo-700 inline-flex items-center justify-center"
              >
                {isVi ? 'Mở kế hoạch đóng hàng' : 'Open Load Plan'}
              </Link>
              <button
                type="button"
                onClick={() => setShowNexusDocsModal(false)}
                className="px-3 h-7 rounded-lg border border-slate-300 bg-white text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer inline-flex items-center justify-center"
              >
                Đóng
              </button>
            </div>
          </div>
        </div>
      )}

      {showMismatchModal && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4"
          onClick={() => setShowMismatchModal(false)}
        >
          <div
            className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-2xl max-h-[80vh] flex flex-col"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between px-4 py-3 border-b border-slate-200">
              <div>
                <h3 className="text-sm font-bold text-slate-900">
                  {isVi ? 'Danh sách PO lệch số lượng giữa Tổng hợp đơn hàng & Phiếu đóng gói' : 'POs with Quantity Mismatch (Shipping Summary vs Packing List)'}
                </h3>
                <p className="text-[11px] text-slate-500">
                  Tổng cộng: {mismatchList.length} PO cần kiểm tra đối chiếu
                </p>
              </div>
              <button
                onClick={() => setShowMismatchModal(false)}
                className="p-1 rounded-md text-slate-500 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="overflow-auto flex-1 p-4">
              {mismatchList.length === 0 ? (
                <div className="py-8 text-center text-sm text-emerald-700 font-medium">
                  Tất cả PO đã có Packing List đều khớp tổng số lượng với Shipping Summary.
                </div>
              ) : (
                <table className="w-full text-xs border-collapse">
                  <thead className="sticky top-0 bg-slate-50 text-slate-600">
                    <tr>
                      <th className="px-2.5 py-2 text-left font-semibold">{isVi ? 'Mã đơn nhà máy' : 'Factory PO'}</th>
                      <th className="px-2.5 py-2 text-left font-semibold">{isVi ? 'Mã đơn hàng' : 'PO Number'}</th>
                      <th className="px-2.5 py-2 text-right font-semibold">SL (SS)</th>
                      <th className="px-2.5 py-2 text-right font-semibold">SL (PL)</th>
                      <th className="px-2.5 py-2 text-right font-semibold">Chênh lệch</th>
                      <th className="px-2.5 py-2 text-center font-semibold">Xử lý</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {mismatchList.map((m) => (
                      <tr key={m.factoryPo} className="hover:bg-slate-50">
                        <td className="px-2.5 py-2 font-medium text-slate-900">{m.factoryPo}</td>
                        <td className="px-2.5 py-2 text-slate-600">{m.poNumber}</td>
                        <td className="px-2.5 py-2 text-right">{m.ssQty.toLocaleString()}</td>
                        <td className="px-2.5 py-2 text-right">{m.plQty.toLocaleString()}</td>
                        <td
                          className={`px-2.5 py-2 text-right font-semibold ${
                            m.diff > 0 ? 'text-amber-700' : 'text-rose-700'
                          }`}
                        >
                          {m.diff > 0 ? `+${m.diff.toLocaleString()}` : m.diff.toLocaleString()}
                        </td>
                        <td className="px-2.5 py-2 text-center">
                          <Link
                            href="/packing-list"
                            className="inline-flex items-center px-2 py-1 rounded bg-slate-900 text-white text-[11px] font-medium hover:bg-slate-800"
                          >
                            {isVi ? 'Mở phiếu đóng gói' : 'Open PL'}
                          </Link>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
            <div className="px-4 py-3 border-t border-slate-200 flex justify-end gap-2">
              <button
                onClick={() => setShowMismatchModal(false)}
                className="px-3 h-7 rounded-lg border border-slate-300 bg-white text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer inline-flex items-center justify-center"
              >
                Đóng
              </button>
            </div>
          </div>
        </div>
      )}
      {showMismatchModal && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4"
          onClick={() => setShowMismatchModal(false)}
        >
          <div
            className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-2xl max-h-[80vh] flex flex-col"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between px-4 py-3 border-b border-slate-200">
              <div>
                <h3 className="text-sm font-bold text-slate-900">
                  {isVi ? 'Danh sách PO lệch số lượng giữa Tổng hợp đơn hàng & Phiếu đóng gói' : 'POs with Quantity Mismatch (Shipping Summary vs Packing List)'}
                </h3>
                <p className="text-[11px] text-slate-500">
                  Tổng cộng: {mismatchList.length} PO cần kiểm tra đối chiếu
                </p>
              </div>
              <button
                onClick={() => setShowMismatchModal(false)}
                className="p-1 rounded-md text-slate-500 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="overflow-auto flex-1 p-4">
              {mismatchList.length === 0 ? (
                <div className="py-8 text-center text-sm text-emerald-700 font-medium">
                  Tất cả PO đã có Packing List đều khớp tổng số lượng với Shipping Summary.
                </div>
              ) : (
                <table className="w-full text-xs border-collapse">
                  <thead className="sticky top-0 bg-slate-50 text-slate-600">
                    <tr>
                      <th className="px-2.5 py-2 text-left font-semibold">{isVi ? 'Mã đơn nhà máy' : 'Factory PO'}</th>
                      <th className="px-2.5 py-2 text-left font-semibold">{isVi ? 'Mã đơn hàng' : 'PO Number'}</th>
                      <th className="px-2.5 py-2 text-right font-semibold">SL (SS)</th>
                      <th className="px-2.5 py-2 text-right font-semibold">SL (PL)</th>
                      <th className="px-2.5 py-2 text-right font-semibold">Chênh lệch</th>
                      <th className="px-2.5 py-2 text-center font-semibold">Xử lý</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {mismatchList.map((m) => (
                      <tr key={m.factoryPo} className="hover:bg-slate-50">
                        <td className="px-2.5 py-2 font-medium text-slate-900">{m.factoryPo}</td>
                        <td className="px-2.5 py-2 text-slate-600">{m.poNumber}</td>
                        <td className="px-2.5 py-2 text-right">{m.ssQty.toLocaleString()}</td>
                        <td className="px-2.5 py-2 text-right">{m.plQty.toLocaleString()}</td>
                        <td
                          className={`px-2.5 py-2 text-right font-semibold ${
                            m.diff > 0 ? 'text-amber-700' : 'text-rose-700'
                          }`}
                        >
                          {m.diff > 0 ? `+${m.diff.toLocaleString()}` : m.diff.toLocaleString()}
                        </td>
                        <td className="px-2.5 py-2 text-center">
                          <Link
                            href="/packing-list"
                            className="inline-flex items-center px-2 py-1 rounded bg-slate-900 text-white text-[11px] font-medium hover:bg-slate-800"
                          >
                            {isVi ? 'Mở phiếu đóng gói' : 'Open PL'}
                          </Link>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
            <div className="px-4 py-3 border-t border-slate-200 flex justify-end gap-2">
              <button
                onClick={() => setShowMismatchModal(false)}
                className="px-3 h-7 rounded-lg border border-slate-300 bg-white text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer inline-flex items-center justify-center"
              >
                Đóng
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
