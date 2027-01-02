'use client';

import React, { useEffect, useMemo, useState } from 'react';
import Link from 'next/link';
import ExcelJS from 'exceljs';
import { supabase, calcTotalFob } from '@/lib/supabase';
import { useLanguage } from '@/components/LanguageProvider';
import { useAuth } from '@/components/AuthProvider';

interface SummaryRow {
  id?: string | number;
  factory_po_number?: string;
  po_number?: string;
  customer?: string;
  buyer?: string;
  invoice_no?: string;
  invoice_date?: string;
  actual_ship_date?: string;
  ship_window_end_date?: string;
  cargo_ready_date?: string;
  order_receive_date?: string | null;
  created_at?: string;
  status?: string;
  quantity_prs?: number;
  qty?: number;
  unit_price_usd?: number;
  extra_cost_usd?: number;
  total_fob_amount?: number;
  [key: string]: any;
}

function getRowQty(r: SummaryRow): number {
  const direct = Number(r.quantity_prs ?? r.total_pairs ?? r.order_qty ?? r.qty ?? r.pairs ?? 0);
  if (direct > 0) return direct;
  if (r.sizes_json && typeof r.sizes_json === 'object') {
    const jsonSum = Object.values(r.sizes_json).reduce((acc: number, v: any) => acc + (Number(v) || 0), 0);
    if (jsonSum > 0) return jsonSum;
  }
  if (r.sizes && typeof r.sizes === 'object') {
    const jsonSum = Object.values(r.sizes).reduce((acc: number, v: any) => acc + (Number(v) || 0), 0);
    if (jsonSum > 0) return jsonSum;
  }
  let sum = 0;
  for (const k of Object.keys(r)) {
    if (k.startsWith('size_') || k.startsWith('sz_')) {
      sum += Number(r[k] || 0);
    }
  }
  if (sum > 0) return sum;
  const unitPrice = Number(r.unit_price_usd ?? 0);
  if (unitPrice > 0) {
    try {
      const fob = Number(calcTotalFob(r as any));
      if (!Number.isNaN(fob) && fob > 0) return Math.round(fob / unitPrice);
    } catch {
      // ignore
    }
    const directFob = Number(r.total_fob_amount ?? 0);
    if (directFob > 0) return Math.round(directFob / unitPrice);
  }
  return 0;
}

function getRowRevenue(r: SummaryRow): number {
  try {
    const val = Number(calcTotalFob(r as any));
    if (!Number.isNaN(val) && val > 0) return val;
  } catch {
    // fallback below
  }
  const direct = Number(r.total_fob_amount ?? 0);
  if (direct > 0) return direct;
  return getRowQty(r) * Number(r.unit_price_usd ?? 0);
}

function getCustomer(r: SummaryRow): string {
  const raw = String((r as Record<string, unknown>).buyer_name ?? r.customer ?? r.buyer ?? '').trim().toUpperCase();
  if (raw) return raw;
  return 'UNKNOWN';
}

function isCancelled(r: SummaryRow): boolean {
  if (String(r.old_swed || '').trim() === 'Cancelled') return true;
  const st = String(r.status || '').toLowerCase();
  return st.includes('cancel');
}

function isShipped(r: SummaryRow): boolean {
  return String(r.old_swed || '').trim() === 'Shipped';
}

function isSampleOrder(r: SummaryRow): boolean {
  const txt = `${r.po_category || ''} ${r.order_type || ''} ${r.po_type || ''} ${r.category || ''} ${r.remark || ''}`.toLowerCase();
  return /(sample|sms|proto|cfm|dev|salesman)/.test(txt);
}

function parseDate(s?: string | null): Date | null {
  if (!s) return null;
  const d = new Date(s);
  return Number.isNaN(d.getTime()) ? null : d;
}

function getISOWeekInfo(date: Date): { key: string; year: number; week: number; start: Date; end: Date } {
  const d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const weekNo = Math.ceil(((d.getTime() - yearStart.getTime()) / 86400000 + 1) / 7);
  const monday = new Date(d);
  monday.setUTCDate(d.getUTCDate() - 3);
  const sunday = new Date(monday);
  sunday.setUTCDate(monday.getUTCDate() + 6);
  const key = `${d.getUTCFullYear()}-W${String(weekNo).padStart(2, '0')}`;
  return { key, year: d.getUTCFullYear(), week: weekNo, start: monday, end: sunday };
}

function fmtShortDate(d: Date): string {
  const dd = String(d.getUTCDate()).padStart(2, '0');
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const yyyy = d.getUTCFullYear();
  return `${dd}/${mm}/${yyyy}`;
}

function fmtNumber(n: number): string {
  return Math.round(n).toLocaleString('en-US');
}

function fmtUSD(n: number): string {
  return '$' + Math.round(n).toLocaleString('en-US');
}

function getTodayYYYYMMDD(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}${m}${d}`;
}

export default function PaymentTrackingPage() {
  const { loading: authLoading, isAdmin, hasPermission } = useAuth();
  const canView = isAdmin || hasPermission('payment_tracking', 'view');
  const canExport = isAdmin || hasPermission('payment_tracking', 'export');
  const { locale } = useLanguage();
  const isVi = locale === 'vi';
  const [rows, setRows] = useState<SummaryRow[]>([]);
  const [aspShippedMap, setAspShippedMap] = useState(() => new Map<string, { qty: number; lastDate: string; entries: Array<{ date: string; qty: number }> }>());
  const [selectedWeeks, setSelectedWeeks] = useState<string[] | null>(null);
  const [showWeekFilter, setShowWeekFilter] = useState(false);
  const [draftWeeks, setDraftWeeks] = useState<string[] | null>(null);
  // Tải các tuần đã tick từ localStorage (tức thì) và Supabase (đồng bộ đa thiết bị)
  useEffect(() => {
    let cancelled = false;
    const PREF_KEY = 'payment_tracking_selected_weeks';
    try {
      const cached = localStorage.getItem(PREF_KEY);
      if (cached !== null) {
        const parsed = JSON.parse(cached);
        setSelectedWeeks(Array.isArray(parsed) ? (parsed as string[]) : null);
      }
    } catch {
      // ignore localStorage error
    }
    (async () => {
      try {
        const { data: { user } } = await supabase.auth.getUser();
        if (!user || cancelled) return;
        const { data, error } = await supabase
          .from('user_preferences')
          .select('pref_value')
          .eq('user_id', user.id)
          .eq('pref_key', PREF_KEY)
          .maybeSingle();
        if (error) {
          console.error('[PaymentTracking] Load weeks pref error:', error.message);
          return;
        }
        if (!cancelled && data) {
          const val = data.pref_value;
          const next = Array.isArray(val) ? (val as string[]) : null;
          setSelectedWeeks(next);
          try {
            localStorage.setItem(PREF_KEY, JSON.stringify(next));
          } catch {
            // ignore
          }
        }
      } catch (e) {
        console.error('[PaymentTracking] Load weeks pref failed:', e);
      }
    })();
    return () => { cancelled = true; };
  }, []);
  const [forecastRows, setForecastRows] = useState<Array<{ buyer_name?: string; style_name?: string; month_key?: string; forecast_qty?: number; est_unit_price?: number }>>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [customerFilter, setCustomerFilter] = useState<string>('ALL');
  const [orderTypeFilter, setOrderTypeFilter] = useState<'ALL' | 'BULK' | 'SAMPLE'>('ALL');
  const [selectedYears, setSelectedYears] = useState<string[]>([String(new Date().getFullYear())]);
  const yearLabel = selectedYears.length > 0 ? [...selectedYears].sort().join(', ') : '';

  // Tải các năm đã tick từ localStorage (tức thì) và Supabase (đồng bộ đa thiết bị)
  useEffect(() => {
    let cancelled = false;
    const PREF_KEY = 'payment_tracking_selected_years';
    try {
      const cached = localStorage.getItem(PREF_KEY);
      if (cached !== null) {
        const parsed = JSON.parse(cached);
        if (Array.isArray(parsed) && parsed.length > 0) {
          setSelectedYears(parsed as string[]);
        }
      }
    } catch {
      // ignore localStorage error
    }
    (async () => {
      try {
        const { data: { user } } = await supabase.auth.getUser();
        if (!user || cancelled) return;
        const { data, error } = await supabase
          .from('user_preferences')
          .select('pref_value')
          .eq('user_id', user.id)
          .eq('pref_key', PREF_KEY)
          .maybeSingle();
        if (error) {
          console.error('[PaymentTracking] Load years pref error:', error.message);
          return;
        }
        if (!cancelled && data && Array.isArray(data.pref_value) && data.pref_value.length > 0) {
          const next = data.pref_value as string[];
          setSelectedYears(next);
          try {
            localStorage.setItem(PREF_KEY, JSON.stringify(next));
          } catch {
            // ignore
          }
        }
      } catch (e) {
        console.error('[PaymentTracking] Load years pref failed:', e);
      }
    })();
    return () => { cancelled = true; };
  }, []);

  const loadData = async () => {
    setLoading(true);
    setError(null);
    const [ssRes, dnRes, dniRes, fcRes] = await Promise.all([
      supabase.from('shipping_summary').select('*'),
      supabase.from('delivery_notes').select('id, delivery_date'),
      supabase.from('delivery_note_items').select('*'),
      supabase.from('style_forecasts').select('buyer_name, style_name, month_key, forecast_qty, est_unit_price'),
    ]);
    if (!fcRes.error && fcRes.data) {
      setForecastRows(fcRes.data);
    }
    if (ssRes.error) {
      setError(ssRes.error.message);
      setRows([]);
      setAspShippedMap(new Map());
    } else {
      setRows((ssRes.data as SummaryRow[]) || []);
      const dnDateById = new Map<string, string>();
      for (const dn of (dnRes.data || []) as Array<{ id: string; delivery_date?: string | null }>) {
        if (dn.id) dnDateById.set(dn.id, String(dn.delivery_date || '').trim());
      }
      const map = new Map<string, { qty: number; lastDate: string; entries: Array<{ date: string; qty: number }> }>();
      for (const it of (dniRes.data || []) as Array<Record<string, unknown>>) {
        const fpo = String(it.factory_po_number ?? it.fpo ?? it.factory_po ?? it['Factory PO Number'] ?? '').trim().toLowerCase();
        if (!fpo) continue;
        const q = Number(it.quantity_prs ?? it.quantity_prs ?? it.qty ?? it.shipped_qty ?? it.total_prs ?? 0) || 0;
        const d = dnDateById.get(String(it.dn_id || '')) || '';
        const prev = map.get(fpo) || { qty: 0, lastDate: '', entries: [] };
        map.set(fpo, {
          qty: prev.qty + q,
          lastDate: d && (!prev.lastDate || d > prev.lastDate) ? d : prev.lastDate,
          entries: q > 0 ? [...prev.entries, { date: d || prev.lastDate, qty: q }] : prev.entries,
        });
      }
      setAspShippedMap(map);
    }
    setLoading(false);
  };

  useEffect(() => {
    loadData();
  }, []);

  const currentWeekInfo = useMemo(() => getISOWeekInfo(new Date()), []);

  const customers = useMemo(() => {
    const s = new Set<string>();
    rows.forEach((r) => {
      if (!isCancelled(r)) s.add(getCustomer(r));
    });
    return Array.from(s).sort();
  }, [rows]);

  // Bang tra gia du kien tu Forecast / Estimated Price (dung khi unit_price_usd = 0)
  const estPriceMap = useMemo(() => {
    const byExact = new Map<string, number>();
    const byItem = new Map<string, number>();
    const byModelColor = new Map<string, number>();
    const byModel = new Map<string, { sum: number; cnt: number }>();

    for (const f of forecastRows) {
      const price = Number(f.est_unit_price || 0);
      if (price <= 0) continue;
      const s = String(f.style_name || '').trim();
      const parts = s.split('|').map((x) => x.trim());
      const model = (parts[0] || '').toLowerCase();
      const item = (parts[1] || '').toLowerCase();
      const color = (parts.slice(2).join(' | ') || '').toLowerCase();
      const b = String(f.buyer_name || '').trim().toUpperCase();

      byExact.set(`${b}||${s.toLowerCase()}`, price);
      if (item && item !== 'all item' && item !== 'tba') byItem.set(`${b}||${item}`, price);
      if (model && color) byModelColor.set(`${b}||${model}||${color}`, price);
      if (model) {
        const cur = byModel.get(`${b}||${model}`) || { sum: 0, cnt: 0 };
        byModel.set(`${b}||${model}`, { sum: cur.sum + price, cnt: cur.cnt + 1 });
      }
    }

    return (buyer: string, styleName?: string, item?: string, color?: string): number => {
      const b = String(buyer || '').trim().toUpperCase();
      const s = String(styleName || '').trim().toLowerCase();
      const it = String(item || '').trim().toLowerCase();
      const col = String(color || '').trim().toLowerCase();
      if (s && byExact.has(`${b}||${s}`)) return byExact.get(`${b}||${s}`)!;
      if (it && byItem.has(`${b}||${it}`)) return byItem.get(`${b}||${it}`)!;
      const modelPart = s.split('|')[0]?.trim() || s;
      if (modelPart && col && byModelColor.has(`${b}||${modelPart}||${col}`)) {
        return byModelColor.get(`${b}||${modelPart}||${col}`)!;
      }
      if (modelPart && byModel.has(`${b}||${modelPart}`)) {
        const m = byModel.get(`${b}||${modelPart}`)!;
        return m.cnt > 0 ? m.sum / m.cnt : 0;
      }
      return 0;
    };
  }, [forecastRows]);
  const years = useMemo(() => {
    const s = new Set<string>([String(new Date().getFullYear())]);
    rows.forEach((r) => {
      const sd = parseDate(r.actual_ship_date || r.invoice_date);
      if (sd) s.add(String(sd.getFullYear()));
      const cd = parseDate(r.order_receive_date || r.created_at);
      if (cd) s.add(String(cd.getFullYear()));
    });
    return Array.from(s).sort((a, b) => Number(b) - Number(a));
  }, [rows]);

  const activeRows = useMemo(() => {
    return rows.filter((r) => {
      if (isCancelled(r)) return false;
      if (customerFilter !== 'ALL' && getCustomer(r) !== customerFilter) return false;
      return true;
    });
  }, [rows, customerFilter]);

  const report = useMemo(() => {
    let onHandQty = 0;
    let projectedRev = 0;
    let shippedQtyYTD = 0;
    let shippedRevYTD = 0;
    let newThisWeekQty = 0;
    let newThisWeekRev = 0;
    let shippedThisWeekQty = 0;
    let shippedThisWeekRev = 0;
    let newThisWeekPOs = 0;

    type WeekBucket = {
      key: string;
      label: string;
      dateRange: string;
      newQty: number;
      newBulkQty: number;
      newSampleQty: number;
      newRev: number;
      newBulkRev: number;
      newSampleRev: number;
      newPOs: Set<string>;
      shippedQty: number;
      shippedBulkQty: number;
      shippedSampleQty: number;
      shippedRev: number;
      shippedBulkRev: number;
      shippedSampleRev: number;
      invoices: Set<string>;
    };

    const weekMap = new Map<string, WeekBucket>();
    const ensureWeek = (info: ReturnType<typeof getISOWeekInfo>) => {
      let b = weekMap.get(info.key);
      if (!b) {
        b = {
          key: info.key,
          label: `W${String(info.week).padStart(2, '0')} - ${info.year}`,
          dateRange: `${fmtShortDate(info.start)} - ${fmtShortDate(info.end)}`,
          newQty: 0,
          newBulkQty: 0,
          newSampleQty: 0,
          newRev: 0,
          newBulkRev: 0,
          newSampleRev: 0,
          newPOs: new Set(),
          shippedQty: 0,
          shippedBulkQty: 0,
          shippedSampleQty: 0,
          shippedRev: 0,
          shippedBulkRev: 0,
          shippedSampleRev: 0,
          invoices: new Set(),
        };
        weekMap.set(info.key, b);
      }
      return b;
    };

    type CustBucket = {
      customer: string;
      totalQty: number;
      projectedRev: number;
      newWeekQty: number;
      newWeekRev: number;
      shippedWeekQty: number;
      shippedWeekRev: number;
      shippedQty: number;
      shippedRev: number;
    };
    const custMap = new Map<string, CustBucket>();
    const ensureCust = (c: string) => {
      let cb = custMap.get(c);
      if (!cb) {
        cb = {
          customer: c,
          totalQty: 0,
          projectedRev: 0,
          newWeekQty: 0,
          newWeekRev: 0,
          shippedWeekQty: 0,
          shippedWeekRev: 0,
          shippedQty: 0,
          shippedRev: 0,
        };
        custMap.set(c, cb);
      }
      return cb;
    };

    activeRows.forEach((r) => {
      const qty = getRowQty(r);
      let rev = getRowRevenue(r);
      const cust = getCustomer(r);
      const cb = ensureCust(cust);

      if (rev <= 0 && qty > 0) {
        const recAll = r as Record<string, unknown>;
        const fbPrice = estPriceMap(
          cust,
          String(recAll.style_description || recAll.style_name || recAll.model || ''),
          String(recAll.buyer_item_number || recAll.item || recAll.sku || ''),
          String(recAll.color_description || recAll.color || '')
        );
        if (fbPrice > 0) rev = qty * fbPrice;
      }

      onHandQty += qty;
      projectedRev += rev;
      cb.totalQty += qty;
      cb.projectedRev += rev;

      const createdDate = parseDate(r.order_receive_date || r.created_at);
      if (createdDate) {
        const cInfo = getISOWeekInfo(createdDate);
        if (selectedYears.includes(String(cInfo.year))) {
          const wb = ensureWeek(cInfo);
          wb.newQty += qty;
          wb.newRev += rev;
          if (isSampleOrder(r)) {
            wb.newSampleQty += qty;
            wb.newSampleRev += rev;
          } else {
            wb.newBulkQty += qty;
            wb.newBulkRev += rev;
          }
          if (r.factory_po_number) wb.newPOs.add(r.factory_po_number);
        }
        if (cInfo.key === currentWeekInfo.key) {
          newThisWeekQty += qty;
          newThisWeekRev += rev;
          newThisWeekPOs += 1;
          cb.newWeekQty += qty;
          cb.newWeekRev += rev;
        }
      }

      const fpoKey = String(r.factory_po_number || '').trim().toLowerCase();
      const aspInfo = getCustomer(r) === 'ASP' ? aspShippedMap.get(fpoKey) : undefined;
      const effectiveShippedQty =
        aspInfo && aspInfo.qty > 0
          ? Math.min(aspInfo.qty, qty > 0 ? qty : aspInfo.qty)
          : isShipped(r)
          ? qty
          : 0;
      const effectiveShippedRev =
        effectiveShippedQty > 0 && qty > 0 ? rev * (effectiveShippedQty / qty) : isShipped(r) ? rev : 0;

      if (effectiveShippedQty > 0) {
        shippedQtyYTD += effectiveShippedQty;
        shippedRevYTD += effectiveShippedRev;
        cb.shippedQty += effectiveShippedQty;
        cb.shippedRev += effectiveShippedRev;

        if (aspInfo && aspInfo.entries.length > 0) {
          const ratio = qty > 0 && effectiveShippedQty > 0 ? effectiveShippedQty / aspInfo.qty : 1;
          for (const e of aspInfo.entries) {
            const eQty = e.qty * ratio;
            const eRev = qty > 0 ? rev * (eQty / qty) : 0;
            const eDate = parseDate(e.date || r.actual_ship_date || r.invoice_date);
            if (!eDate) continue;
            const sInfo = getISOWeekInfo(eDate);
            if (sInfo.key === currentWeekInfo.key) {
              shippedThisWeekQty += eQty;
              shippedThisWeekRev += eRev;
              cb.shippedWeekQty += eQty;
              cb.shippedWeekRev += eRev;
            }
            if (selectedYears.includes(String(sInfo.year))) {
              const wb = ensureWeek(sInfo);
              wb.shippedQty += eQty;
              wb.shippedRev += eRev;
              if (isSampleOrder(r)) {
                wb.shippedSampleQty += eQty;
                wb.shippedSampleRev += eRev;
              } else {
                wb.shippedBulkQty += eQty;
                wb.shippedBulkRev += eRev;
              }
              if (r.invoice_no) wb.invoices.add(String(r.invoice_no));
            }
          }
        } else {
          const shipDate = parseDate(aspInfo?.lastDate || r.actual_ship_date || r.invoice_date);
          if (shipDate) {
            const sInfo = getISOWeekInfo(shipDate);
            if (sInfo.key === currentWeekInfo.key) {
              shippedThisWeekQty += effectiveShippedQty;
              shippedThisWeekRev += effectiveShippedRev;
              cb.shippedWeekQty += effectiveShippedQty;
              cb.shippedWeekRev += effectiveShippedRev;
            }
            if (selectedYears.includes(String(sInfo.year))) {
              const wb = ensureWeek(sInfo);
              wb.shippedQty += effectiveShippedQty;
              wb.shippedRev += effectiveShippedRev;
              if (isSampleOrder(r)) {
                wb.shippedSampleQty += effectiveShippedQty;
                wb.shippedSampleRev += effectiveShippedRev;
              } else {
                wb.shippedBulkQty += effectiveShippedQty;
                wb.shippedBulkRev += effectiveShippedRev;
              }
              if (r.invoice_no) wb.invoices.add(String(r.invoice_no));
            }
          }
        }
      }
    });

    const sortedWeeks = Array.from(weekMap.values()).sort((a, b) => a.key.localeCompare(b.key));
    let cumQty = 0;
    let cumBulkQty = 0;
    let cumSampleQty = 0;
    let cumRev = 0;
    let cumBulkRev = 0;
    let cumSampleRev = 0;
    const weeklyRows = sortedWeeks.map((w) => {
      cumQty += w.shippedQty;
      cumBulkQty += w.shippedBulkQty || 0;
      cumSampleQty += w.shippedSampleQty || 0;
      cumRev += w.shippedRev;
      cumBulkRev += w.shippedBulkRev || 0;
      cumSampleRev += w.shippedSampleRev || 0;
      return {
        ...w,
        cumQty,
        cumBulkQty,
        cumSampleQty,
        cumRev,
        cumBulkRev,
        cumSampleRev,
        invoiceCount: w.invoices.size,
        invoiceList: Array.from(w.invoices).slice(0, 3).join(', '),
        poCount: w.newPOs.size,
      };
    });

    const customerRows = Array.from(custMap.values())
      .map((c) => ({
        ...c,
        remainingQty: Math.max(0, c.totalQty - c.shippedQty),
        remainingRev: Math.max(0, c.projectedRev - c.shippedRev),
        completionPct: c.totalQty > 0 ? (c.shippedQty / c.totalQty) * 100 : 0,
      }))
      .sort((a, b) => b.totalQty - a.totalQty);

    const remainingQty = Math.max(0, onHandQty - shippedQtyYTD);
    const completionPct = onHandQty > 0 ? (shippedQtyYTD / onHandQty) * 100 : 0;

    return {
      onHandQty,
      projectedRev,
      shippedQtyYTD,
      shippedRevYTD,
      remainingQty,
      completionPct,
      newThisWeekQty,
      newThisWeekRev,
      shippedThisWeekQty,
      shippedThisWeekRev,
      newThisWeekPOs,
      weeklyRows,
      customerRows,
    };
  }, [activeRows, selectedYears, currentWeekInfo.key]);

  const handleExportExcel = async () => {
    if (!canExport) {
      alert('Bạn không có quyền Export Excel báo cáo thanh toán.');
      return;
    }
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Shipping Portal';
    wb.created = new Date();

    const exportDateStr = new Date().toLocaleDateString('en-GB', {
      day: '2-digit',
      month: 'short',
      year: 'numeric',
    });

    const thinBorder: Partial<ExcelJS.Borders> = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };

    const totalBorder: Partial<ExcelJS.Borders> = {
      top: { style: 'medium', color: { argb: 'FF334155' } },
      left: { style: 'thin', color: { argb: 'FF94A3B8' } },
      bottom: { style: 'double', color: { argb: 'FF334155' } },
      right: { style: 'thin', color: { argb: 'FF94A3B8' } },
    };

    // ==================== SHEET 1: By Week ====================
    const ws1 = wb.addWorksheet('By Week', {
      views: [{ state: 'frozen', ySplit: 5, zoomScale: 85 }],
      pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
    });

    ws1.mergeCells('A1:N1');
    const t1 = ws1.getCell('A1');
    t1.value = 'PAYMENT & REVENUE TRACKING — WEEKLY SUMMARY';
    t1.font = { name: 'Calibri', size: 18, bold: true, color: { argb: 'FF1D4ED8' } };
    t1.alignment = { vertical: 'middle', horizontal: 'left', wrapText: false };
    ws1.getRow(1).height = 30;

    ws1.mergeCells('A2:N2');
    const sub1 = ws1.getCell('A2');
    sub1.value = `Year: ${yearLabel}   |   Exported: ${exportDateStr}   |   Customer: ${report.customerRows.length === 1 ? report.customerRows[0].customer : 'All Customers'}`;
    sub1.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF475569' } };
    sub1.alignment = { vertical: 'middle', horizontal: 'left' };
    ws1.getRow(2).height = 18;
    ws1.getRow(3).height = 8;

    // 2-tier Header (Row 4 & Row 5)
    ws1.getRow(4).values = [
      'Week',
      'Date Range',
      'New Orders (PRS)',
      '',
      'New Order Value ($)',
      '',
      'Shipped (PRS)',
      '',
      'Weekly Value ($)',
      '',
      'Shipped YTD (PRS)',
      '',
      'Value YTD ($)',
      '',
    ];
    ws1.getRow(5).values = [
      '',
      '',
      'Bulk',
      'Sample',
      'Bulk',
      'Sample',
      'Bulk',
      'Sample',
      'Bulk',
      'Sample',
      'Bulk',
      'Sample',
      'Bulk',
      'Sample',
    ];

    ws1.mergeCells('A4:A5');
    ws1.mergeCells('B4:B5');
    ws1.mergeCells('C4:D4');
    ws1.mergeCells('E4:F4');
    ws1.mergeCells('G4:H4');
    ws1.mergeCells('I4:J4');
    ws1.mergeCells('K4:L4');
    ws1.mergeCells('M4:N4');

    ws1.getRow(4).height = 22;
    ws1.getRow(5).height = 20;

    for (let r = 4; r <= 5; r++) {
      for (let col = 1; col <= 14; col++) {
        const cell = ws1.getCell(r, col);
        cell.font = {
          name: 'Calibri',
          size: r === 4 ? 10 : 9,
          bold: true,
          color: { argb: 'FFFFFFFF' },
        };
        const hColor =
          col >= 3 && col <= 6
            ? (r === 4 ? 'FF065F46' : 'FF047857') // New Orders - xanh lá
            : col >= 7 && col <= 10
            ? (r === 4 ? 'FF1E40AF' : 'FF1D4ED8') // Weekly Shipped - xanh dương
            : col >= 11 && col <= 14
            ? (r === 4 ? 'FF0F766E' : 'FF0D9488') // YTD Cumulative - xanh ngọc
            : (r === 4 ? 'FF1E293B' : 'FF334155'); // Week & Date Range - slate
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: hColor },
        };
        cell.alignment = {
          vertical: 'middle',
          horizontal: col <= 2 ? 'left' : 'center',
          wrapText: false,
        };
        cell.border = {
          top: { style: 'thin', color: { argb: 'FF64748B' } },
          left: { style: 'thin', color: { argb: 'FF64748B' } },
          bottom: { style: 'thin', color: { argb: 'FF64748B' } },
          right: { style: 'thin', color: { argb: 'FF64748B' } },
        };
      }
    }

    const wStartRow = 6;
    report.weeklyRows.forEach((w: any, idx: number) => {
      const row = ws1.addRow([
        w.label,
        w.dateRange,
        w.newBulkQty || 0,
        w.newSampleQty || 0,
        w.newBulkRev || 0,
        w.newSampleRev || 0,
        w.shippedBulkQty || 0,
        w.shippedSampleQty || 0,
        w.shippedBulkRev || 0,
        w.shippedSampleRev || 0,
        w.cumBulkQty || 0,
        w.cumSampleQty || 0,
        w.cumBulkRev || 0,
        w.cumSampleRev || 0,
      ]);
      row.height = 20;
      const isAlt = idx % 2 === 1;
      for (let col = 1; col <= 14; col++) {
        const cell = row.getCell(col);
        cell.font = { name: 'Calibri', size: 10, bold: col === 1 };
        cell.border = thinBorder;
        if (col >= 3 && col <= 6) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFDF5' } };
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF047857' } };
        } else if (col >= 7 && col <= 10) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFF6FF' } };
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1D4ED8' } };
        } else if (col >= 11 && col <= 14) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF0FDFA' } };
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F766E' } };
        } else if (isAlt) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
        }
        if (col <= 2) {
          cell.alignment = { vertical: 'middle', horizontal: 'left' };
        } else {
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          if ([3, 4, 7, 8, 11, 12].includes(col)) {
            cell.numFmt = '#,##0';
          } else {
            cell.numFmt = '"$"#,##0';
          }
        }
      }
    });

    const wEndRow = ws1.rowCount;
    if (report.weeklyRows.length > 0) {
      const totRow = ws1.addRow([
        `Total (${yearLabel})`,
        '',
        { formula: `SUM(C${wStartRow}:C${wEndRow})` },
        { formula: `SUM(D${wStartRow}:D${wEndRow})` },
        { formula: `SUM(E${wStartRow}:E${wEndRow})` },
        { formula: `SUM(F${wStartRow}:F${wEndRow})` },
        { formula: `SUM(G${wStartRow}:G${wEndRow})` },
        { formula: `SUM(H${wStartRow}:H${wEndRow})` },
        { formula: `SUM(I${wStartRow}:I${wEndRow})` },
        { formula: `SUM(J${wStartRow}:J${wEndRow})` },
        { formula: `K${wEndRow}` },
        { formula: `L${wEndRow}` },
        { formula: `M${wEndRow}` },
        { formula: `N${wEndRow}` },
      ]);
      ws1.mergeCells(`A${totRow.number}:B${totRow.number}`);
      totRow.height = 24;
      for (let col = 1; col <= 14; col++) {
        const cell = totRow.getCell(col);
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
        cell.border = totalBorder;
        if (col <= 2) {
          cell.alignment = { vertical: 'middle', horizontal: 'left' };
        } else {
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          cell.numFmt = [3, 4, 7, 8, 11, 12].includes(col) ? '#,##0' : '"$"#,##0';
        }
      }
    }

    const wWidths = [14, 24, 12, 11, 15, 13, 12, 11, 15, 13, 12, 11, 15, 13];
    wWidths.forEach((width, i) => {
      ws1.getColumn(i + 1).width = width;
    });

    // ==================== SHEET 2: By Customer ====================
    const ws2 = wb.addWorksheet('By Customer', {
      views: [{ state: 'frozen', ySplit: 4, zoomScale: 85 }],
      pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
    });

    ws2.mergeCells('A1:L1');
    const t2 = ws2.getCell('A1');
    t2.value = 'PAYMENT & REVENUE TRACKING — SUMMARY BY CUSTOMER';
    t2.font = { name: 'Calibri', size: 18, bold: true, color: { argb: 'FF1D4ED8' } };
    t2.alignment = { vertical: 'middle', horizontal: 'left', wrapText: false };
    ws2.getRow(1).height = 30;

    ws2.mergeCells('A2:L2');
    const sub2 = ws2.getCell('A2');
    sub2.value = `Year: ${yearLabel}   |   Exported: ${exportDateStr}`;
    sub2.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF475569' } };
    sub2.alignment = { vertical: 'middle', horizontal: 'left' };
    ws2.getRow(2).height = 18;
    ws2.getRow(3).height = 8;

    const cHeaders = [
      'Customer',
      'Total Orders (PRS)',
      'Expected Value ($)',
      'New This Week (PRS)',
      'New Week Value ($)',
      'Shipped This Week (PRS)',
      'Shipped Week Value ($)',
      'Total Shipped (PRS)',
      'Total Shipped Value ($)',
      'Remaining (PRS)',
      'Remaining Value ($)',
      'Progress %',
    ];
    const cHeaderRow = ws2.addRow(cHeaders);
    cHeaderRow.height = 26;
    for (let col = 1; col <= 12; col++) {
      const cell = cHeaderRow.getCell(col);
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      const hColor =
        col === 4 || col === 5
          ? 'FF065F46' // New This Week - xanh lá đậm
          : col === 6 || col === 7
          ? 'FF1E40AF' // Shipped This Week - xanh dương đậm
          : col === 8 || col === 9
          ? 'FF0F766E' // Total Shipped - xanh ngọc đậm
          : col === 10 || col === 11
          ? 'FFB45309' // Remaining - cam đậm
          : 'FF1E293B'; // Còn lại - slate đậm
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: hColor } };
      cell.alignment = {
        vertical: 'middle',
        horizontal: col === 1 ? 'left' : 'right',
        wrapText: false,
      };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF64748B' } },
        left: { style: 'thin', color: { argb: 'FF64748B' } },
        bottom: { style: 'thin', color: { argb: 'FF64748B' } },
        right: { style: 'thin', color: { argb: 'FF64748B' } },
      };
    }

    const cStartRow = 5;
    report.customerRows.forEach((c: any, idx: number) => {
      const row = ws2.addRow([
        c.customer,
        c.totalQty || 0,
        c.projectedRev || 0,
        c.newWeekQty || 0,
        c.newWeekRev || 0,
        c.shippedWeekQty || 0,
        c.shippedWeekRev || 0,
        c.shippedQty || 0,
        c.shippedRev || 0,
        c.remainingQty || 0,
        c.remainingRev || 0,
        c.totalQty > 0 ? c.shippedQty / c.totalQty : 0,
      ]);
      row.height = 21;
      const isAlt = idx % 2 === 1;
      for (let col = 1; col <= 12; col++) {
        const cell = row.getCell(col);
        cell.font = { name: 'Calibri', size: 10, bold: col === 1 };
        cell.border = thinBorder;
        if (col === 4 || col === 5) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFDF5' } };
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF047857' } };
        } else if (col === 6 || col === 7) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFF6FF' } };
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1D4ED8' } };
        } else if (col === 8 || col === 9) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF0FDFA' } };
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F766E' } };
        } else if (col === 10 || col === 11) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFBEB' } };
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FFB45309' } };
        } else if (isAlt) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
        }
        if (col === 1) {
          cell.alignment = { vertical: 'middle', horizontal: 'left' };
        } else {
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          if (col === 12) {
            cell.numFmt = '0.0%';
          } else if ([2, 4, 6, 8, 10].includes(col)) {
            cell.numFmt = '#,##0';
          } else {
            cell.numFmt = '"$"#,##0';
          }
        }
      }
    });

    const cEndRow = ws2.rowCount;
    if (report.customerRows.length > 0) {
      const totRow2 = ws2.addRow([
        'TOTAL',
        { formula: `SUM(B${cStartRow}:B${cEndRow})` },
        { formula: `SUM(C${cStartRow}:C${cEndRow})` },
        { formula: `SUM(D${cStartRow}:D${cEndRow})` },
        { formula: `SUM(E${cStartRow}:E${cEndRow})` },
        { formula: `SUM(F${cStartRow}:F${cEndRow})` },
        { formula: `SUM(G${cStartRow}:G${cEndRow})` },
        { formula: `SUM(H${cStartRow}:H${cEndRow})` },
        { formula: `SUM(I${cStartRow}:I${cEndRow})` },
        { formula: `SUM(J${cStartRow}:J${cEndRow})` },
        { formula: `SUM(K${cStartRow}:K${cEndRow})` },
        { formula: `IF(B${cEndRow + 1}>0,H${cEndRow + 1}/B${cEndRow + 1},0)` },
      ]);
      totRow2.height = 24;
      for (let col = 1; col <= 12; col++) {
        const cell = totRow2.getCell(col);
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
        cell.border = totalBorder;
        if (col === 1) {
          cell.alignment = { vertical: 'middle', horizontal: 'left' };
        } else {
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          if (col === 12) {
            cell.numFmt = '0.0%';
          } else if ([2, 4, 6, 8, 10].includes(col)) {
            cell.numFmt = '#,##0';
          } else {
            cell.numFmt = '"$"#,##0';
          }
        }
      }
    }

    const cWidths = [16, 20, 19, 20, 21, 22, 22, 19, 21, 17, 19, 14];
    cWidths.forEach((width, i) => {
      ws2.getColumn(i + 1).width = width;
    });

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${getTodayYYYYMMDD()}_Payment_Revenue_Report.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const allWeekKeys = useMemo(
    () => report.weeklyRows.map((w) => w.key),
    [report.weeklyRows]
  );

  const visibleWeeklyRows = useMemo(() => {
    if (selectedWeeks === null) return report.weeklyRows;
    const set = new Set(selectedWeeks);
    return report.weeklyRows.filter((w) => set.has(w.key));
  }, [report.weeklyRows, selectedWeeks]);

  const openWeekDropdown = () => {
    setShowWeekFilter((v) => {
      const next = !v;
      if (next) setDraftWeeks(selectedWeeks === null ? null : [...selectedWeeks]);
      return next;
    });
  };

  const toggleDraftWeekKey = (key: string) => {
    setDraftWeeks((prev) => {
      const base = prev === null ? allWeekKeys : prev;
      if (base.includes(key)) return base.filter((k) => k !== key);
      return [...base, key];
    });
  };

  const applyWeekFilter = () => {
    const PREF_KEY = 'payment_tracking_selected_weeks';
    const nextValue: string[] | null =
      draftWeeks === null || draftWeeks.length === allWeekKeys.length ? null : draftWeeks;
    setSelectedWeeks(nextValue);
    setShowWeekFilter(false);
    try {
      localStorage.setItem(PREF_KEY, JSON.stringify(nextValue));
    } catch {
      // ignore localStorage error
    }
    (async () => {
      try {
        const { data: { user } } = await supabase.auth.getUser();
        if (!user) return;
        const { error } = await supabase.from('user_preferences').upsert(
          {
            user_id: user.id,
            pref_key: PREF_KEY,
            pref_value: nextValue,
            updated_at: new Date().toISOString(),
          },
          { onConflict: 'user_id,pref_key' }
        );
        if (error) {
          console.error('[PaymentTracking] Save weeks pref error:', error.message);
        }
      } catch (e) {
        console.error('[PaymentTracking] Save weeks pref failed:', e);
      }
    })();
  };
  const forecastYearPlan = useMemo(() => {
    const fcYears = selectedYears.filter((y) => Number(y) > 2026).sort();
    const MONTHS = ['01','02','03','04','05','06','07','08','09','10','11','12'];
    const LABELS = ['JAN','FEB','MAR','APR','MAY','JUN','JUL','AUG','SEP','OCT','NOV','DEC'];
    const custFilter = String(customerFilter || 'ALL').toUpperCase();

    const byMonth = fcYears.flatMap((targetYr) =>
      MONTHS.map((m, idx) => ({
        monthKey: `${targetYr}-${m}`,
        label: `${LABELS[idx]}-${targetYr.slice(2)}`,
        inHandQty: 0,
        inHandRev: 0,
        fcQty: 0,
        fcRev: 0,
        missingPriceQty: 0,
        qty: 0,
        estRev: 0,
        estWeeklyQty: 0,
        estWeeklyRev: 0,
        source: 'FC' as 'IN_HAND' | 'FC',
      }))
    );
    const mMap = new Map(byMonth.map((x) => [x.monthKey, x]));

    // 1. Gom don hang chinh thuc (In-hand) theo ship_window_end_date (bo qua don Cancelled)
    for (const r of rows) {
      const recAll = r as Record<string, unknown>;
      const statusText = `${recAll.old_swed || ''} ${recAll.status || ''} ${recAll.order_status || ''} ${recAll.payment_status || ''} ${recAll.po_category || ''} ${recAll.remark || ''} ${recAll.buyer_name || ''}`.toLowerCase();
      if (statusText.includes('cancel')) continue;

      const cust = String(r.customer || r.buyer_name || '').trim().toUpperCase();
      if (custFilter !== 'ALL' && cust !== custFilter) continue;

      const rawDate = String(
        recAll.ship_window_end_date ||
        recAll.ship_window_end ||
        recAll.ex_factory_date ||
        recAll.crd ||
        ''
      ).trim();
      const mk = rawDate.slice(0, 7);
      const bucket = mMap.get(mk);
      if (!bucket) continue;

      const q = getRowQty(r);
      if (q <= 0) continue;

      let rev = getRowRevenue(r);
      if (rev <= 0) {
        const fbPrice = estPriceMap(
          cust,
          String(recAll.style_description || recAll.style_name || recAll.model || ''),
          String(recAll.buyer_item_number || recAll.item || recAll.sku || ''),
          String(recAll.color_description || recAll.color || '')
        );
        if (fbPrice > 0) rev = q * fbPrice;
        else bucket.missingPriceQty += q;
      }
      bucket.inHandQty += q;
      bucket.inHandRev += rev;
    }

    // 2. Gom du lieu Forecast (chi dung cho thang chua co don In-hand)
    for (const f of forecastRows) {
      const mk = String(f.month_key || '');
      const bucket = mMap.get(mk);
      if (!bucket) continue;
      const b = String(f.buyer_name || '').trim().toUpperCase();
      if (custFilter !== 'ALL' && b !== custFilter) continue;
      const q = Number(f.forecast_qty || 0);
      const p = Number(f.est_unit_price || 0);
      bucket.fcQty += q;
      if (p > 0) bucket.fcRev += q * p;
      else if (q > 0 && bucket.inHandQty === 0) bucket.missingPriceQty += q;
    }

    let totalQty = 0;
    let totalRev = 0;
    for (const b of byMonth) {
      if (b.inHandQty > 0) {
        b.source = 'IN_HAND';
        b.qty = b.inHandQty;
        b.estRev = b.inHandRev;
      } else {
        b.source = 'FC';
        b.qty = b.fcQty;
        b.estRev = b.fcRev;
      }
      b.estWeeklyQty = Math.round(b.qty / 4);
      b.estWeeklyRev = b.estRev / 4;
      totalQty += b.qty;
      totalRev += b.estRev;
    }

    return {
      targetYr: fcYears.join(', '),
      rows: byMonth.filter((x) => x.qty > 0),
      totalQty,
      totalRev,
    };
  }, [rows, forecastRows, selectedYears, customerFilter, estPriceMap]);
  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 p-6">
      <div className="max-w-[1440px] mx-auto space-y-6">
        {/* Header */}
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div>
            <div className="text-xs text-slate-500 mb-1">
              <Link href="/" className="hover:underline">
                Shipping Portal
              </Link>{' '}
              &gt; <span className="text-slate-700 font-medium">{isVi ? 'Theo dõi Doanh thu & Thanh toán' : 'Payment & Revenue Tracking'}</span>
            </div>
            <h1 className="text-2xl font-bold tracking-tight text-slate-900">
              {isVi ? 'Theo dõi Doanh thu & Thanh toán' : 'Payment & Revenue Tracking'}
            </h1>
            <p className="text-sm text-slate-500 mt-0.5">
              {isVi ? 'Theo dõi số lượng xuất hàng theo tuần, đơn mới nhận, doanh thu thực tế và tổng đơn đang có' : 'Track weekly shipments, new orders, total revenue, and current orders'}
            </p>
          </div>

          <div className="flex flex-wrap items-end gap-3">
            <div>
              <label className="block text-[11px] font-medium text-slate-500 mb-1">{isVi ? 'Khách hàng' : 'Customer'}</label>
              <select
                value={customerFilter}
                onChange={(e) => setCustomerFilter(e.target.value)}
                className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-sm font-medium focus:outline-none focus:ring-2 focus:ring-blue-500"
              >
                <option value="ALL">{isVi ? 'Tất cả khách hàng' : 'All Customers'}</option>
                {customers.map((c) => (
                  <option key={c} value={c}>
                    {c}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-500 mb-1">{isVi ? 'Năm' : 'Year'}</label>
              <div className="flex items-center gap-1.5 bg-white border border-slate-300 rounded-lg px-2 py-1">
                {years.map((y) => {
                  const checked = selectedYears.includes(y);
                  return (
                    <label
                      key={y}
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md text-xs font-semibold cursor-pointer transition-colors ${
                        checked
                          ? 'bg-blue-600 text-white shadow-sm'
                          : 'bg-slate-50 text-slate-700 hover:bg-slate-100'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => {
                          const next = selectedYears.includes(y)
                            ? (selectedYears.length > 1 ? selectedYears.filter((item) => item !== y) : selectedYears)
                            : [...selectedYears, y].sort();
                          setSelectedYears(next);
                          const PREF_KEY = 'payment_tracking_selected_years';
                          try {
                            localStorage.setItem(PREF_KEY, JSON.stringify(next));
                          } catch {
                            // ignore
                          }
                          (async () => {
                            try {
                              const { data: { user } } = await supabase.auth.getUser();
                              if (!user) return;
                              const { error } = await supabase.from('user_preferences').upsert(
                                {
                                  user_id: user.id,
                                  pref_key: PREF_KEY,
                                  pref_value: next,
                                  updated_at: new Date().toISOString(),
                                },
                                { onConflict: 'user_id,pref_key' }
                              );
                              if (error) {
                                console.error('[PaymentTracking] Save years pref error:', error.message);
                              }
                            } catch (e) {
                              console.error('[PaymentTracking] Save years pref failed:', e);
                            }
                          })();
                        }}
                        className="h-3.5 w-3.5 rounded accent-white cursor-pointer"
                      />
                      <span>{y}</span>
                    </label>
                  );
                })}
              </div>
            </div>

            <button
              onClick={loadData}
              className="h-9 px-3.5 rounded-lg border border-slate-300 bg-white text-sm font-medium text-slate-700 hover:bg-slate-100"
            >
              Refresh
            </button>

            <button
              onClick={handleExportExcel}
              disabled={loading || rows.length === 0}
              className="h-9 px-4 rounded-lg bg-blue-600 text-white text-sm font-semibold hover:bg-blue-700 disabled:opacity-50"
            >
              Export Excel
            </button>
          </div>
        </div>

        {error && (
          <div className="p-3 rounded-lg bg-rose-50 border border-rose-200 text-rose-700 text-sm">
            Lỗi tải dữ liệu: {error}
          </div>
        )}

        {/* 5 KPI Cards */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <div className="text-xs font-medium text-slate-500">{isVi ? 'Tổng đơn đang có' : 'Total Orders'}</div>
            <div className="text-2xl font-bold mt-1">{fmtNumber(report.onHandQty)} PRS</div>
            <div className="text-xs text-slate-500 mt-1">
              {isVi ? 'Đã xuất' : 'Shipped'}: {fmtNumber(report.shippedQtyYTD)} | {isVi ? 'Còn lại' : 'Remaining'}: {fmtNumber(report.remainingQty)}
            </div>
            <div className="w-full h-1.5 bg-slate-100 rounded-full mt-2.5 overflow-hidden">
              <div
                className="h-full bg-blue-600 rounded-full"
                style={{ width: `${Math.min(100, report.completionPct)}%` }}
              />
            </div>
          </div>

          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <div className="text-xs font-medium text-slate-500">{isVi ? 'Tổng tiền dự kiến' : 'Expected Total Value'}</div>
            <div className="text-2xl font-bold mt-1">{fmtUSD(report.projectedRev)}</div>
            <div className="text-xs text-slate-500 mt-1">{isVi ? 'Tính theo tổng đơn hàng đang có' : 'Based on all current orders'}</div>
          </div>

          <div className="bg-white rounded-xl border border-emerald-200 p-4 shadow-sm">
            <div className="text-xs font-medium text-slate-500">{isVi ? 'Đơn mới nhận tuần này' : 'New Orders This Week'}</div>
            <div className="text-2xl font-bold text-emerald-600 mt-1">
              +{fmtNumber(report.newThisWeekQty)} PRS
            </div>
            <div className="text-xs text-slate-500 mt-1">
              {report.newThisWeekPOs} {isVi ? 'PO mới thêm' : 'new POs added'} (W{String(currentWeekInfo.week).padStart(2, '0')})
            </div>
          </div>

          <div className="bg-white rounded-xl border border-emerald-200 p-4 shadow-sm">
            <div className="text-xs font-medium text-slate-500">{isVi ? 'Tiền dự kiến (Đơn mới)' : 'Expected Value (New Orders)'}</div>
            <div className="text-2xl font-bold text-emerald-600 mt-1">
              +{fmtUSD(report.newThisWeekRev)}
            </div>
            <div className="text-xs text-slate-500 mt-1">{isVi ? 'Ước tính từ đơn mới nhận tuần này' : 'From new orders received this week'}</div>
          </div>

          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <div className="text-xs font-medium text-slate-500">{isVi ? 'Tổng đã xuất từ đầu năm' : 'Total Shipped'}</div>
            <div className="text-2xl font-bold mt-1">{fmtNumber(report.shippedQtyYTD)} PRS</div>
            <div className="text-xs text-slate-500 mt-1">
              {isVi ? 'Tổng tiền đã xuất' : 'Total Shipped Value'}: <b>{fmtUSD(report.shippedRevYTD)}</b>
            </div>
            <span className="inline-block mt-2 px-2 py-0.5 rounded-full text-[11px] font-semibold bg-slate-100 text-slate-700">
              {report.completionPct.toFixed(1)}% {isVi ? 'Hoàn thành' : 'Done'}
            </span>
          </div>
        </div>

        {/* Table 1: Weekly Shipment, New Orders & Revenue */}
        <div className="bg-white rounded-xl border border-slate-200 shadow-sm">
          <div className="px-5 py-4 border-b border-slate-200">
            <h2 className="text-base font-bold text-slate-900">
              {isVi ? 'Tổng hợp đơn hàng & Doanh thu theo khách hàng' : 'Summary by Customer'}
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              {isVi ? 'Tóm tắt tổng đơn đang có, đơn mới tuần này, đã xuất và còn chưa xuất theo từng khách' : 'Overview of total orders, new orders this week, shipped, and remaining by customer'}
            </p>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-sm">
              <thead>
                <tr className="bg-slate-800 text-white text-left text-xs">
                  <th className="py-3 px-4 font-semibold">{isVi ? 'Khách hàng' : 'Customer'}</th>
                  <th className="py-3 px-4 font-semibold text-right">{isVi ? 'Tổng đơn (Đôi)' : 'Total Orders (PRS)'}</th>
                  <th className="py-3 px-4 font-semibold text-right">{isVi ? 'Tổng tiền dự kiến ($)' : 'Expected Value ($)'}</th>
                  <th className="py-3 px-4 font-semibold text-right">{isVi ? 'Mới tuần này (Đôi)' : 'New This Week (PRS)'}</th>
                  <th className="py-3 px-4 font-semibold text-right">{isVi ? 'Tiền mới tuần này ($)' : 'New Week Value ($)'}</th>
                  <th className="py-3 px-4 font-semibold text-right">{isVi ? 'Xuất tuần này (Đôi)' : 'Shipped This Week (PRS)'}</th>
                  <th className="py-3 px-4 font-semibold text-right">{isVi ? 'Tiền xuất tuần này ($)' : 'Shipped Week Value ($)'}</th>
                  <th className="py-3 px-4 font-semibold text-right">{isVi ? 'Đã xuất (Đôi)' : 'Shipped (PRS)'}</th>
                  <th className="py-3 px-4 font-semibold text-right">{isVi ? 'Tiền đã xuất ($)' : 'Shipped Value ($)'}</th>
                  <th className="py-3 px-4 font-semibold text-right">{isVi ? 'Chưa xuất (Đôi)' : 'Remaining (PRS)'}</th>
                  <th className="py-3 px-4 font-semibold text-right">{isVi ? 'Tiền chưa xuất ($)' : 'Remaining Value ($)'}</th>
                  <th className="py-3 px-4 font-semibold">{isVi ? 'Tiến độ %' : 'Progress %'}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {report.customerRows.map((c) => (
                  <tr key={c.customer} className="hover:bg-slate-50">
                    <td className="py-2.5 px-4 font-bold text-slate-900">{c.customer}</td>
                    <td className="py-2.5 px-4 text-right">{fmtNumber(c.totalQty)}</td>
                    <td className="py-2.5 px-4 text-right">{fmtUSD(c.projectedRev)}</td>
                    <td className="py-2.5 px-4 text-right text-emerald-700">
                      {fmtNumber(c.newWeekQty)}
                    </td>
                    <td className="py-2.5 px-4 text-right text-emerald-700">
                      {fmtUSD(c.newWeekRev)}
                    </td>
                    <td className="py-2.5 px-4 text-right text-blue-700 font-medium">
                      {fmtNumber(c.shippedWeekQty)}
                    </td>
                    <td className="py-2.5 px-4 text-right text-blue-700 font-medium">
                      {fmtUSD(c.shippedWeekRev)}
                    </td>
                    <td className="py-2.5 px-4 text-right font-medium">{fmtNumber(c.shippedQty)}</td>
                    <td className="py-2.5 px-4 text-right font-medium">{fmtUSD(c.shippedRev)}</td>
                    <td className="py-2.5 px-4 text-right">{fmtNumber(c.remainingQty)}</td>
                    <td className="py-2.5 px-4 text-right">{fmtUSD(c.remainingRev)}</td>
                    <td className="py-2.5 px-4 min-w-[140px]">
                      <div className="flex items-center gap-2">
                        <div className="flex-1 h-2 bg-slate-100 rounded-full overflow-hidden">
                          <div
                            className="h-full bg-blue-600 rounded-full"
                            style={{ width: `${Math.min(100, c.completionPct)}%` }}
                          />
                        </div>
                        <span className="text-xs font-semibold text-slate-700 w-11 text-right">
                          {c.completionPct.toFixed(1)}%
                        </span>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="bg-slate-100 font-bold text-slate-900 border-t border-slate-200">
                  <td className="py-3 px-4">{isVi ? 'TỔNG CỘNG' : 'TOTAL'}</td>
                  <td className="py-3 px-4 text-right">{fmtNumber(report.onHandQty)}</td>
                  <td className="py-3 px-4 text-right">{fmtUSD(report.projectedRev)}</td>
                  <td className="py-3 px-4 text-right text-emerald-700">
                    {fmtNumber(report.newThisWeekQty)}
                  </td>
                  <td className="py-3 px-4 text-right text-emerald-700">
                    {fmtUSD(report.newThisWeekRev)}
                  </td>
                  <td className="py-3 px-4 text-right text-blue-700">
                    {fmtNumber(report.shippedThisWeekQty)}
                  </td>
                  <td className="py-3 px-4 text-right text-blue-700">
                    {fmtUSD(report.shippedThisWeekRev)}
                  </td>
                  <td className="py-3 px-4 text-right">{fmtNumber(report.shippedQtyYTD)}</td>
                  <td className="py-3 px-4 text-right">{fmtUSD(report.shippedRevYTD)}</td>
                  <td className="py-3 px-4 text-right">{fmtNumber(report.remainingQty)}</td>
                  <td className="py-3 px-4 text-right">
                    {fmtUSD(Math.max(0, report.projectedRev - report.shippedRevYTD))}
                  </td>
                  <td className="py-3 px-4 text-right">{report.completionPct.toFixed(1)}%</td>
                </tr>
              </tfoot>
            </table>
          </div>
        </div>

        <div className="bg-white rounded-xl border border-slate-200 shadow-sm">
          <div className="px-5 py-4 border-b border-slate-200">
            <h2 className="text-base font-bold text-slate-900">
              {isVi ? 'Xuất hàng, Đơn mới & Doanh thu theo tuần' : 'Weekly Shipments, New Orders & Revenue'}
            </h2>
            <div className="flex flex-wrap items-center justify-between gap-2">
              <p className="text-xs text-slate-500 mt-0.5">
                {isVi ? `Chi tiết từng tuần: số lượng đơn mới nhận, số lượng đã xuất và doanh thu lũy kế (${yearLabel})` : `Weekly summary of new orders, shipped quantity, and total revenue (${yearLabel})`}
              </p>
              <div className="relative">
                <button
                  type="button"
                  onClick={openWeekDropdown}
                  className="px-3 py-1.5 text-xs font-medium rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 flex items-center gap-1.5"
                >
                  <span>
                    {selectedWeeks === null
                      ? (isVi ? `Tất cả tuần (${allWeekKeys.length})` : `All Weeks (${allWeekKeys.length})`)
                      : (isVi ? `Đã chọn ${selectedWeeks.length}/${allWeekKeys.length} tuần` : `Weeks: ${selectedWeeks.length}/${allWeekKeys.length}`)}
                  </span>
                  <span className="text-[10px]">▼</span>
                </button>
                {showWeekFilter && (
                  <div className="absolute right-0 mt-1.5 w-72 bg-white border border-slate-200 rounded-xl shadow-xl z-50 p-2 flex flex-col">
                    <div className="flex items-center justify-between px-2 py-1.5 border-b border-slate-100 mb-1">
                      <button
                        type="button"
                        onClick={() => setDraftWeeks(null)}
                        className="text-[11px] font-semibold text-blue-600 hover:underline"
                      >
                        {isVi ? 'Chọn tất cả' : 'Select all'}
                      </button>
                      <button
                        type="button"
                        onClick={() => setDraftWeeks([])}
                        className="text-[11px] font-semibold text-slate-500 hover:underline"
                      >
                        {isVi ? 'Bỏ chọn' : 'Clear'}
                      </button>
                    </div>
                    <div className="max-h-60 overflow-y-auto">
                    {report.weeklyRows.map((w) => {
                      const wkKey = w.key;
                      const checked = draftWeeks === null ? true : draftWeeks.includes(wkKey);
                      if (authLoading) {
    return (
      <div className="p-8 max-w-lg mx-auto text-center text-sm text-slate-500">
        Đang kiểm tra quyền truy cập...
      </div>
    );
  }

  if (!canView) {
    return (
      <div className="p-8 max-w-lg mx-auto text-center space-y-3">
        <h1 className="text-lg font-bold text-red-600">Không có quyền truy cập</h1>
        <p className="text-sm text-slate-600">Bạn chưa được cấp quyền xem trang Payment Tracking. Vui lòng liên hệ Admin.</p>
        <Link href="/" className="inline-block px-4 py-2 text-xs font-medium rounded-lg bg-slate-800 text-white hover:bg-slate-700">
          ← Về trang chủ
        </Link>
      </div>
    );
  }

  return (
                        <label
                          key={wkKey}
                          className="flex items-center gap-2 px-2 py-1.5 rounded-lg hover:bg-slate-50 cursor-pointer text-xs text-slate-700"
                        >
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleDraftWeekKey(wkKey)}
                            className="rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                          />
                          <span className="font-semibold">{w.label}</span>
                          <span className="text-[10px] text-slate-400 ml-auto">{w.dateRange}</span>
                        </label>
                      );
                    })}
                    </div>
                    <div className="flex items-center justify-end gap-2 pt-2 mt-1 border-t border-slate-100 px-1">
                      <button
                        type="button"
                        onClick={() => setShowWeekFilter(false)}
                        className="px-3 py-1 text-xs font-medium rounded-lg border border-slate-300 text-slate-600 hover:bg-slate-50"
                      >
                        {isVi ? 'Hủy' : 'Cancel'}
                      </button>
                      <button
                        type="button"
                        onClick={applyWeekFilter}
                        className="px-3 py-1 text-xs font-semibold rounded-lg bg-blue-600 text-white hover:bg-blue-700"
                      >
                        OK
                      </button>
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>
          <div className="flex items-center justify-end gap-1.5 px-4 py-2 border-t border-slate-100 bg-slate-50/70">
            {([
              { key: 'ALL', label: isVi ? 'Tất cả (All)' : 'All Orders' },
              { key: 'BULK', label: 'Bulk Only' },
              { key: 'SAMPLE', label: 'Sample Only' },
            ] as const).map((opt) => (
              <button
                key={opt.key}
                type="button"
                onClick={() => setOrderTypeFilter(opt.key)}
                className={`px-2.5 h-7 text-xs font-semibold rounded-lg border transition ${
                  orderTypeFilter === opt.key
                    ? 'bg-blue-600 text-white border-blue-600'
                    : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-100'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs">
              <thead>
                <tr className="bg-slate-800 text-white text-center">
                  <th rowSpan={2} className="py-2.5 px-3 font-semibold text-left border-r border-slate-500">{isVi ? 'Tuần' : 'Week'}</th>
                  <th rowSpan={2} className="py-2.5 px-3 font-semibold text-left border-r border-slate-500">{isVi ? 'Khoảng ngày' : 'Date Range'}</th>
                  <th colSpan={orderTypeFilter === 'ALL' ? 2 : 1} className="py-1.5 px-2 font-semibold border-b border-r border-slate-500">{isVi ? 'Đơn mới (Đôi)' : 'New Orders (PRS)'}</th>
                  <th colSpan={orderTypeFilter === 'ALL' ? 2 : 1} className="py-1.5 px-2 font-semibold border-b border-r border-slate-500">{isVi ? 'Tiền đơn mới ($)' : 'New Order Value ($)'}</th>
                  <th colSpan={orderTypeFilter === 'ALL' ? 2 : 1} className="py-1.5 px-2 font-semibold border-b border-r border-slate-500">{isVi ? 'Xuất trong tuần (Đôi)' : 'Shipped (PRS)'}</th>
                  <th colSpan={orderTypeFilter === 'ALL' ? 2 : 1} className="py-1.5 px-2 font-semibold border-b border-r border-slate-500">{isVi ? 'Tiền trong tuần ($)' : 'Weekly Value ($)'}</th>
                  <th colSpan={orderTypeFilter === 'ALL' ? 2 : 1} className="py-1.5 px-2 font-semibold border-b border-r border-slate-500">{isVi ? 'Đã xuất lũy kế (Đôi)' : 'Shipped YTD (PRS)'}</th>
                  <th colSpan={orderTypeFilter === 'ALL' ? 2 : 1} className="py-1.5 px-2 font-semibold border-b border-slate-700">{isVi ? 'Doanh thu lũy kế ($)' : 'Value YTD ($)'}</th>
                </tr>
                <tr className="bg-slate-700 text-slate-100 text-[11px] text-right">
                  {orderTypeFilter !== 'SAMPLE' && <th className="py-1 px-2 font-medium">Bulk</th>}
                  {orderTypeFilter !== 'BULK' && <th className="py-1 px-2 font-medium border-r border-slate-500">Sample</th>}
                  {orderTypeFilter !== 'SAMPLE' && <th className="py-1 px-2 font-medium">Bulk</th>}
                  {orderTypeFilter !== 'BULK' && <th className="py-1 px-2 font-medium border-r border-slate-500">Sample</th>}
                  {orderTypeFilter !== 'SAMPLE' && <th className="py-1 px-2 font-medium">Bulk</th>}
                  {orderTypeFilter !== 'BULK' && <th className="py-1 px-2 font-medium border-r border-slate-500">Sample</th>}
                  {orderTypeFilter !== 'SAMPLE' && <th className="py-1 px-2 font-medium">Bulk</th>}
                  {orderTypeFilter !== 'BULK' && <th className="py-1 px-2 font-medium border-r border-slate-500">Sample</th>}
                  {orderTypeFilter !== 'SAMPLE' && <th className="py-1 px-2 font-medium">Bulk</th>}
                  {orderTypeFilter !== 'BULK' && <th className="py-1 px-2 font-medium border-r border-slate-500">Sample</th>}
                  {orderTypeFilter !== 'SAMPLE' && <th className="py-1 px-2 font-medium">Bulk</th>}
                  {orderTypeFilter !== 'BULK' && <th className="py-1 px-2 font-medium">Sample</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {loading ? (
                  <tr>
                    <td colSpan={orderTypeFilter === 'ALL' ? 14 : 8} className="py-8 text-center text-slate-400">
                      Đang tải dữ liệu...
                    </td>
                  </tr>
                ) : report.weeklyRows.length === 0 ? (
                  <tr>
                    <td colSpan={orderTypeFilter === 'ALL' ? 14 : 8} className="py-8 text-center text-slate-400">
                      Chưa có dữ liệu xuất hàng hoặc đơn mới trong năm {yearLabel}.
                    </td>
                  </tr>
                ) : (
                  visibleWeeklyRows.map((w: any) => (
                    <tr key={w.key} className="hover:bg-slate-50">
                      <td className="py-2 px-3 font-semibold text-slate-900 whitespace-nowrap border-r border-slate-300">{w.label}</td>
                      <td className="py-2 px-3 text-slate-600 whitespace-nowrap border-r border-slate-300">{w.dateRange}</td>
                      {orderTypeFilter !== 'SAMPLE' && <td className="py-2 px-2 text-right font-medium text-emerald-700">{fmtNumber(w.newBulkQty || 0)}</td>}
                      {orderTypeFilter !== 'BULK' && <td className="py-2 px-2 text-right text-amber-700 border-r border-slate-300">{fmtNumber(w.newSampleQty || 0)}</td>}
                      {orderTypeFilter !== 'SAMPLE' && <td className="py-2 px-2 text-right text-emerald-700">{fmtUSD(w.newBulkRev || 0)}</td>}
                      {orderTypeFilter !== 'BULK' && <td className="py-2 px-2 text-right text-amber-700 border-r border-slate-300">{fmtUSD(w.newSampleRev || 0)}</td>}
                      {orderTypeFilter !== 'SAMPLE' && <td className="py-2 px-2 text-right font-medium">{fmtNumber(w.shippedBulkQty || 0)}</td>}
                      {orderTypeFilter !== 'BULK' && <td className="py-2 px-2 text-right text-slate-600 border-r border-slate-300">{fmtNumber(w.shippedSampleQty || 0)}</td>}
                      {orderTypeFilter !== 'SAMPLE' && <td className="py-2 px-2 text-right font-medium">{fmtUSD(w.shippedBulkRev || 0)}</td>}
                      {orderTypeFilter !== 'BULK' && <td className="py-2 px-2 text-right text-slate-600 border-r border-slate-300">{fmtUSD(w.shippedSampleRev || 0)}</td>}
                      {orderTypeFilter !== 'SAMPLE' && <td className="py-2 px-2 text-right font-semibold">{fmtNumber(w.cumBulkQty || 0)}</td>}
                      {orderTypeFilter !== 'BULK' && <td className="py-2 px-2 text-right font-medium text-slate-600 border-r border-slate-300">{fmtNumber(w.cumSampleQty || 0)}</td>}
                      {orderTypeFilter !== 'SAMPLE' && <td className="py-2 px-2 text-right font-semibold">{fmtUSD(w.cumBulkRev || 0)}</td>}
                      {orderTypeFilter !== 'BULK' && <td className="py-2 px-2 text-right font-medium text-slate-600">{fmtUSD(w.cumSampleRev || 0)}</td>}
                    </tr>
                  ))
                )}
              </tbody>
              {report.weeklyRows.length > 0 && (
                <tfoot>
                  <tr className="bg-slate-100 font-bold text-slate-900 border-t border-slate-200">
                    <td className="py-2.5 px-3 border-r border-slate-400" colSpan={2}>
                      {isVi ? `Tổng cộng (${yearLabel})` : `Total (${yearLabel})`}
                    </td>
                    {orderTypeFilter !== 'SAMPLE' && <td className="py-2.5 px-2 text-right">{fmtNumber(visibleWeeklyRows.reduce((s: number, w: any) => s + (w.newBulkQty || 0), 0))}</td>}
                    {orderTypeFilter !== 'BULK' && <td className="py-2.5 px-2 text-right border-r border-slate-400">{fmtNumber(visibleWeeklyRows.reduce((s: number, w: any) => s + (w.newSampleQty || 0), 0))}</td>}
                    {orderTypeFilter !== 'SAMPLE' && <td className="py-2.5 px-2 text-right">{fmtUSD(visibleWeeklyRows.reduce((s: number, w: any) => s + (w.newBulkRev || 0), 0))}</td>}
                    {orderTypeFilter !== 'BULK' && <td className="py-2.5 px-2 text-right border-r border-slate-400">{fmtUSD(visibleWeeklyRows.reduce((s: number, w: any) => s + (w.newSampleRev || 0), 0))}</td>}
                    {orderTypeFilter !== 'SAMPLE' && <td className="py-2.5 px-2 text-right">{fmtNumber(visibleWeeklyRows.reduce((s: number, w: any) => s + (w.shippedBulkQty || 0), 0))}</td>}
                    {orderTypeFilter !== 'BULK' && <td className="py-2.5 px-2 text-right border-r border-slate-400">{fmtNumber(visibleWeeklyRows.reduce((s: number, w: any) => s + (w.shippedSampleQty || 0), 0))}</td>}
                    {orderTypeFilter !== 'SAMPLE' && <td className="py-2.5 px-2 text-right">{fmtUSD(visibleWeeklyRows.reduce((s: number, w: any) => s + (w.shippedBulkRev || 0), 0))}</td>}
                    {orderTypeFilter !== 'BULK' && <td className="py-2.5 px-2 text-right border-r border-slate-400">{fmtUSD(visibleWeeklyRows.reduce((s: number, w: any) => s + (w.shippedSampleRev || 0), 0))}</td>}
                    {orderTypeFilter !== 'SAMPLE' && <td className="py-2.5 px-2 text-right">{fmtNumber((report.weeklyRows[report.weeklyRows.length - 1] as any)?.cumBulkQty || 0)}</td>}
                    {orderTypeFilter !== 'BULK' && <td className="py-2.5 px-2 text-right border-r border-slate-400">{fmtNumber((report.weeklyRows[report.weeklyRows.length - 1] as any)?.cumSampleQty || 0)}</td>}
                    {orderTypeFilter !== 'SAMPLE' && <td className="py-2.5 px-2 text-right">{fmtUSD((report.weeklyRows[report.weeklyRows.length - 1] as any)?.cumBulkRev || 0)}</td>}
                    {orderTypeFilter !== 'BULK' && <td className="py-2.5 px-2 text-right">{fmtUSD((report.weeklyRows[report.weeklyRows.length - 1] as any)?.cumSampleRev || 0)}</td>}
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </div>

        {/* Du kien xuat & doanh thu theo Forecast (khi nam chua co don xuat thuc te) */}
        {forecastYearPlan.targetYr.length > 0 && forecastYearPlan.rows.length > 0 && (
          <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden mt-6">
            <div className="px-5 py-4 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-emerald-50/50">
              <div>
                <h2 className="text-base font-bold text-slate-900">
                  {isVi
                    ? `Dự kiến xuất hàng & Doanh thu (Forecast ${forecastYearPlan.targetYr})`
                    : `Planned Shipments & Revenue (Forecast ${forecastYearPlan.targetYr})`}
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  {isVi
                    ? 'Tự động lấy số lượng từ Orders Forecast và đơn giá tạm tính từ Estimated Price'
                    : 'Auto-pulled from Orders Forecast qty and Estimated Price unit prices'}
                </p>
              </div>
              <div className="flex items-center gap-3 text-xs font-bold">
                <span className="px-2.5 py-1 rounded-lg bg-slate-100 text-slate-800">
                  {isVi ? 'Tổng SL' : 'Total Qty'}: {Math.round(forecastYearPlan.totalQty).toLocaleString('en-US')} PRS
                </span>
                <span className="px-2.5 py-1 rounded-lg bg-emerald-100 text-emerald-800">
                  {isVi ? 'Doanh thu dự kiến' : 'Est. Revenue'}: {fmtUSD(forecastYearPlan.totalRev)}
                </span>
              </div>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-xs text-left border-collapse">
                <thead className="bg-[#0B1F3A] text-white">
                  <tr>
                    <th className="py-2.5 px-4 font-semibold">{isVi ? 'Tháng' : 'Month'}</th>
                    <th className="py-2.5 px-4 font-semibold">{isVi ? 'Nguồn' : 'Source'}</th>
                    <th className="py-2.5 px-4 font-semibold text-right">{isVi ? 'SL dự kiến (PRS)' : 'Planned Qty (PRS)'}</th>
                    <th className="py-2.5 px-4 font-semibold text-right">{isVi ? 'SL TB/tuần (~4 tuần)' : 'Est. Weekly Qty (~4 wks)'}</th>
                    <th className="py-2.5 px-4 font-semibold text-right">{isVi ? 'Doanh thu dự kiến/tháng ($)' : 'Est. Monthly Revenue ($)'}</th>
                    <th className="py-2.5 px-4 font-semibold text-right">{isVi ? 'Doanh thu TB/tuần ($)' : 'Est. Weekly Revenue ($)'}</th>
                    <th className="py-2.5 px-4 font-semibold text-right">{isVi ? 'Trạng thái' : 'Status'}</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {forecastYearPlan.rows.map((m) => (
                    <tr key={m.monthKey} className="hover:bg-slate-50">
                      <td className="py-2.5 px-4 font-semibold text-slate-800">{m.label}</td>
                      <td className="py-2.5 px-4">
                        {m.source === 'IN_HAND' ? (
                          <span className="px-2 py-0.5 rounded bg-blue-100 text-blue-800 text-[11px] font-semibold">
                            {isVi ? 'Đơn thực tế' : 'In-hand'}
                          </span>
                        ) : (
                          <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-700 text-[11px] font-semibold">
                            {isVi ? 'Dự báo' : 'Forecast'}
                          </span>
                        )}
                      </td>
                      <td className="py-2.5 px-4 text-right font-medium text-slate-900">
                        {Math.round(m.qty).toLocaleString('en-US')}
                      </td>
                      <td className="py-2.5 px-4 text-right text-slate-600">
                        ~{m.estWeeklyQty.toLocaleString('en-US')}
                      </td>
                      <td className="py-2.5 px-4 text-right font-semibold text-emerald-700">
                        {fmtUSD(m.estRev)}
                      </td>
                      <td className="py-2.5 px-4 text-right text-emerald-600">
                        ~{fmtUSD(m.estWeeklyRev)}
                      </td>
                      <td className="py-2.5 px-4 text-right">
                        {m.missingPriceQty > 0 ? (
                          <span className="px-2 py-0.5 rounded bg-amber-100 text-amber-800 text-[11px] font-semibold">
                            {isVi ? 'Thiếu giá' : 'Missing Price'} ({Math.round(m.missingPriceQty).toLocaleString('en-US')} PRS)
                          </span>
                        ) : (
                          <span className="px-2 py-0.5 rounded bg-emerald-100 text-emerald-700 text-[11px] font-semibold">
                            {isVi ? 'Đơn giá dự tính' : 'Est. Price'}
                          </span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

      </div>

        {/* Table 2: Customer Order Bank & Revenue Summary */}
    </div>
  );
}
