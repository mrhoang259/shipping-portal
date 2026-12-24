'use client';

import React, { useEffect, useState, useCallback , useRef} from 'react';
import { useRouter } from 'next/navigation';
import { AlertTriangle, X, ExternalLink, Clock } from 'lucide-react';
import { supabase } from '@/lib/supabase';
import { useAuth } from '@/components/AuthProvider';

export interface DeadlineAlertItem {
  key: string;
  factoryPo: string;
  customerPo: string;
  orderType: string;
  swed: string;
  deadline: string;
  daysLeft: number; // < 0: qua han, 0: hom nay, 1..3: sap den han
  qty: number;
  vbStatus?: string;
}

function parseDateAny(val: unknown): Date | null {
  if (!val) return null;
  const s = String(val).trim();
  if (!s) return null;

  let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (m) {
    const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    return isNaN(d.getTime()) ? null : d;
  }
  m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (m) {
    const d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
    return isNaN(d.getTime()) ? null : d;
  }
  const d = new Date(s);
  if (isNaN(d.getTime())) return null;
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function fmtDate(d: Date): string {
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const yyyy = d.getFullYear();
  return `${dd}/${mm}/${yyyy}`;
}

function calcLoadPlanDeadline(swed: Date, orderType: string): Date | null {
  const ot = orderType.trim().toUpperCase();
  if (ot === 'DIST') {
    // Ngày 22 của tháng trước SWED
    return new Date(swed.getFullYear(), swed.getMonth() - 1, 22);
  }
  if (ot === 'ON') {
    // SWED - 20 ngày
    const d = new Date(swed.getFullYear(), swed.getMonth(), swed.getDate());
    d.setDate(d.getDate() - 20);
    return d;
  }
  return null;
}

function calcVendorBookingDeadline(swed: Date, orderType: string): Date | null {
  const ot = orderType.trim().toUpperCase();
  if (ot === 'DIST') {
    // Ngày 25 của tháng trước SWED
    return new Date(swed.getFullYear(), swed.getMonth() - 1, 25);
  }
  if (ot === 'ON') {
    // SWED - 15 ngày
    const d = new Date(swed.getFullYear(), swed.getMonth(), swed.getDate());
    d.setDate(d.getDate() - 15);
    return d;
  }
  return null;
}

const SESSION_KEY = 'wsv_lp_deadline_popup_shown_v2';

interface Props {
  liveLoadPlanRows?: any[];
  mode: 'popup' | 'banner';
}

export default function LoadPlanDeadlineAlert({ mode, liveLoadPlanRows }: Props) {
  const router = useRouter();
  const { profile, hasPermission, isAdmin } = useAuth();
  const [lpItems, setLpItems] = useState<DeadlineAlertItem[]>([]);
  const [vbItems, setVbItems] = useState<DeadlineAlertItem[]>([]);
  const [activeTab, setActiveTab] = useState<'lp' | 'vb'>('lp');
  const [open, setOpen] = useState(false);

  const canManageLoadPlan =
    isAdmin ||
    hasPermission('load_plan', 'create') ||
    hasPermission('load_plan', 'edit') ||
    hasPermission('load_plan', 'delete');

  const cachedSumRowsRef = useRef<Record<string, unknown>[] | null>(null);

  const checkDeadlines = useCallback(async () => {
    if (!profile || !canManageLoadPlan) return;
    try {
      const [{ data: sumRows, error: sumErr }, { data: lpData, error: lpErr }] =
        await Promise.all([
          cachedSumRowsRef.current
            ? Promise.resolve({ data: cachedSumRowsRef.current, error: null })
            : supabase.from('shipping_summary').select('*'),
          liveLoadPlanRows !== undefined && liveLoadPlanRows.length > 0
            ? Promise.resolve({ data: { rows: liveLoadPlanRows }, error: null })
            : supabase
                .from('load_plan_state')
                .select('rows')
                .eq('id', 'main')
                .maybeSingle(),
        ]);

      if (sumErr || lpErr || !sumRows) return;
      if (!cachedSumRowsRef.current) {
        cachedSumRowsRef.current = sumRows as Record<string, unknown>[];
      }

      const lpRows = Array.isArray(lpData?.rows)
        ? (lpData.rows as Record<string, unknown>[])
        : [];

      const existingPos = new Set<string>();
      const lpRowByPo = new Map<string, Record<string, unknown>>();
      for (const r of lpRows) {
        const fpo = String(r.factory_po_number ?? '').trim().toUpperCase();
        const po = String(r.po_number ?? r.customer_po_number ?? '').trim().toUpperCase();
        if (fpo) {
          existingPos.add(fpo);
          lpRowByPo.set(fpo, r);
        }
        if (po) {
          existingPos.add(po);
          lpRowByPo.set(po, r);
        }
      }

      const now = new Date();
      const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
      const msPerDay = 86400000;

      const nextLpAlerts: DeadlineAlertItem[] = [];
      const nextVbAlerts: DeadlineAlertItem[] = [];

      for (const raw of sumRows as Record<string, unknown>[]) {
        const buyer = String(raw.buyer_name ?? '').trim().toUpperCase();
        if (buyer !== 'ON') continue;

        const status = String(raw.status ?? raw.tab ?? raw.shipment_status ?? '').trim().toLowerCase();
        if (status.includes('shipped') || status.includes('cancel')) continue;

        const orderType = String(raw.order_type ?? '').trim().toUpperCase();
        if (orderType !== 'DIST' && orderType !== 'ON') continue;

        const fpo = String(raw.factory_po_number ?? '').trim();
        const cpo = String(raw.customer_po_number ?? '').trim();
        const fpoU = fpo.toUpperCase();
        const cpoU = cpo.toUpperCase();

        const swedDate = parseDateAny(raw.ship_window_end_date ?? raw.swed);
        if (!swedDate) continue;

        const inLoadPlan = (fpoU && existingPos.has(fpoU)) || (cpoU && existingPos.has(cpoU));
        const matchedLpRow = (fpoU && lpRowByPo.get(fpoU)) || (cpoU && lpRowByPo.get(cpoU)) || null;

        // 1. Cảnh báo chưa có Load Plan
        if (!inLoadPlan) {
          const lpDeadline = calcLoadPlanDeadline(swedDate, orderType);
          if (lpDeadline) {
            const daysLeft = Math.round((lpDeadline.getTime() - today.getTime()) / msPerDay);
            if (daysLeft <= 3) {
              nextLpAlerts.push({
                key: `lp-${fpo || cpo}-${orderType}-${fmtDate(swedDate)}`,
                factoryPo: fpo || '—',
                customerPo: cpo || '—',
                orderType,
                swed: fmtDate(swedDate),
                deadline: fmtDate(lpDeadline),
                daysLeft,
                qty: Number(raw.quantity_prs ?? 0) || 0,
              });
            }
          }
        }

        // 2. Cảnh báo Vendor Booking chưa BOOKED
        const vbStatus = String(matchedLpRow?.vb_status_warning ?? '').trim().toUpperCase();
        if (vbStatus !== 'BOOKED') {
          const vbDeadline = calcVendorBookingDeadline(swedDate, orderType);
          if (vbDeadline) {
            const daysLeft = Math.round((vbDeadline.getTime() - today.getTime()) / msPerDay);
            if (daysLeft <= 3) {
              nextVbAlerts.push({
                key: `vb-${fpo || cpo}-${orderType}-${fmtDate(swedDate)}`,
                factoryPo: fpo || '—',
                customerPo: cpo || '—',
                orderType,
                swed: fmtDate(swedDate),
                deadline: fmtDate(vbDeadline),
                daysLeft,
                qty: Number(raw.quantity_prs ?? 0) || 0,
                vbStatus: vbStatus || (inLoadPlan ? 'CHƯA BOOKED' : 'CHƯA CÓ LP'),
              });
            }
          }
        }
      }

      nextLpAlerts.sort((a, b) => a.daysLeft - b.daysLeft);
      nextVbAlerts.sort((a, b) => a.daysLeft - b.daysLeft);
      setLpItems(nextLpAlerts);
      setVbItems(nextVbAlerts);

      if (mode === 'popup' && (nextLpAlerts.length > 0 || nextVbAlerts.length > 0)) {
        const key = `${SESSION_KEY}_${profile.id}`;
        if (!sessionStorage.getItem(key)) {
          sessionStorage.setItem(key, '1');
          setActiveTab(nextLpAlerts.length > 0 ? 'lp' : 'vb');
          setOpen(true);
        }
      }
    } catch {
      // silent
    }
  }, [profile, canManageLoadPlan, mode]);

  useEffect(() => {
    checkDeadlines();
  }, [checkDeadlines]);

  if (!canManageLoadPlan || (lpItems.length === 0 && vbItems.length === 0)) return null;

  const lpOverdue = lpItems.filter((i) => i.daysLeft < 0).length;
  const vbOverdue = vbItems.filter((i) => i.daysLeft < 0).length;
  const lpMinDays = lpItems.length > 0 ? Math.min(...lpItems.map((i) => i.daysLeft)) : null;
  const vbMinDays = vbItems.length > 0 ? Math.min(...vbItems.map((i) => i.daysLeft)) : null;
  const lpStatusText =
    lpOverdue > 0
      ? `(${lpOverdue} quá hạn)`
      : lpMinDays === 0
      ? '(hôm nay là deadline)'
      : `(còn ${lpMinDays} ngày nữa đến hạn)`;
  const vbStatusText =
    vbOverdue > 0
      ? `(${vbOverdue} quá hạn)`
      : vbMinDays === 0
      ? '(hôm nay là deadline)'
      : `(còn ${vbMinDays} ngày nữa đến hạn)`;
  const lpOrderTypes = Array.from(new Set(lpItems.map((i) => i.orderType))).join('/');
  const vbOrderTypes = Array.from(new Set(vbItems.map((i) => i.orderType))).join('/');

  const currentItems = activeTab === 'lp' ? lpItems : vbItems;

  const renderModal = () => (
    <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/60 p-4">
      <div className="w-full max-w-3xl rounded-xl bg-white shadow-2xl border border-slate-200 overflow-hidden">
        <div className="flex items-center justify-between bg-rose-50 border-b border-rose-200 px-4 py-3 text-slate-900">
          <div className="flex items-center gap-2">
            <AlertTriangle className="w-5 h-5 text-rose-600 shrink-0" />
            <div>
              <h3 className="text-sm font-bold">
                {activeTab === 'lp'
                  ? `Cảnh báo Load Plan (${lpItems.length} PO/FPO chưa có trong Load Plan)`
                  : `Cảnh báo Vendor Booking (${vbItems.length} PO/FPO chưa BOOKED)`}
              </h3>
              <p className="text-[11px] text-slate-500">
                {activeTab === 'lp'
                  ? `${lpOrderTypes.includes('DIST') ? 'Deadline DIST: ngày 22 của tháng trước SWED' : ''}${lpOrderTypes.includes('DIST') && lpOrderTypes.includes('ON') ? ' · ' : ''}${lpOrderTypes.includes('ON') ? 'Deadline ON: SWED - 20 ngày' : ''} · Cảnh báo trước 3 ngày`
                  : `${vbOrderTypes.includes('DIST') ? 'Deadline DIST: ngày 25 của tháng trước SWED' : ''}${vbOrderTypes.includes('DIST') && vbOrderTypes.includes('ON') ? ' · ' : ''}${vbOrderTypes.includes('ON') ? 'Deadline ON: SWED - 15 ngày' : ''} · Cảnh báo trước 3 ngày`}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={() => setOpen(false)}
            className="rounded-lg p-1 text-slate-500 hover:bg-rose-100 hover:text-slate-700 transition"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Tabs chuyển đổi giữa Load Plan và Vendor Booking */}
        <div className="flex items-center gap-2 border-b border-slate-200 bg-slate-50 px-4 py-2">
          {lpItems.length > 0 && (
            <button
              type="button"
              onClick={() => setActiveTab('lp')}
              className={`rounded-lg px-3 py-1.5 text-xs font-semibold transition ${
                activeTab === 'lp'
                  ? 'bg-rose-100 text-rose-800 border border-rose-300'
                  : 'bg-white text-slate-700 border border-slate-200 hover:bg-slate-100'
              }`}
            >
              Load Plan ({lpItems.length})
            </button>
          )}
          {vbItems.length > 0 && (
            <button
              type="button"
              onClick={() => setActiveTab('vb')}
              className={`rounded-lg px-3 py-1.5 text-xs font-semibold transition ${
                activeTab === 'vb'
                  ? 'bg-amber-100 text-amber-800 border border-amber-300'
                  : 'bg-white text-slate-700 border border-slate-200 hover:bg-slate-100'
              }`}
            >
              Vendor Booking ({vbItems.length})
            </button>
          )}
        </div>

        <div className="max-h-[55vh] overflow-auto p-4">
          <table className="w-full text-xs border-collapse">
            <thead className="bg-slate-100 text-slate-700 sticky top-0">
              <tr>
                <th className="border border-slate-200 px-2.5 py-2 text-left">Factory PO</th>
                <th className="border border-slate-200 px-2.5 py-2 text-left">Customer PO</th>
                <th className="border border-slate-200 px-2.5 py-2 text-center">Order Type</th>
                <th className="border border-slate-200 px-2.5 py-2 text-center">SWED</th>
                <th className="border border-slate-200 px-2.5 py-2 text-center whitespace-normal leading-tight max-w-[100px]">
                  {activeTab === 'lp' ? 'Deadline Load Plan' : 'Deadline Vendor Booking'}
                </th>
                <th className="border border-slate-200 px-2.5 py-2 text-right">Qty (PRS)</th>
                {activeTab === 'vb' && (
                  <th className="border border-slate-200 px-2.5 py-2 text-center">VB Status</th>
                )}
                <th className="border border-slate-200 px-2.5 py-2 text-center">Trạng thái</th>
              </tr>
            </thead>
            <tbody>
              {currentItems.map((it) => (
                <tr key={it.key} className={it.daysLeft < 0 ? 'bg-rose-50/30 hover:bg-rose-50/60' : 'bg-amber-50/25 hover:bg-amber-50/50'}>
                  <td className="border border-slate-200 px-2.5 py-1.5 font-semibold text-slate-900">
                    {it.factoryPo}
                  </td>
                  <td className="border border-slate-200 px-2.5 py-1.5 text-slate-700">
                    {it.customerPo}
                  </td>
                  <td className="border border-slate-200 px-2.5 py-1.5 text-center font-medium">
                    {it.orderType}
                  </td>
                  <td className="border border-slate-200 px-2.5 py-1.5 text-center">{it.swed}</td>
                  <td className="border border-slate-200 px-2.5 py-1.5 text-center font-semibold text-rose-700">
                    {it.deadline}
                  </td>
                  <td className="border border-slate-200 px-2.5 py-1.5 text-right">
                    {it.qty.toLocaleString()}
                  </td>
                  {activeTab === 'vb' && (
                    <td className="border border-slate-200 px-2.5 py-1.5 text-center text-[11px] font-semibold text-slate-600">
                      {it.vbStatus}
                    </td>
                  )}
                  <td className="border border-slate-200 px-2.5 py-1.5 text-center whitespace-nowrap">
                    {it.daysLeft < 0 ? (
                      <span className="inline-flex items-center gap-1 rounded-full bg-rose-100 border border-rose-200 px-2 py-0.5 text-[10px] font-semibold text-rose-700">
                        Quá hạn {Math.abs(it.daysLeft)} ngày
                      </span>
                    ) : it.daysLeft === 0 ? (
                      <span className="inline-flex items-center gap-1 rounded-full bg-rose-100 border border-rose-200 px-2 py-0.5 text-[10px] font-semibold text-rose-700">
                        Hôm nay!
                      </span>
                    ) : (
                      <span className="inline-flex items-center gap-1 rounded-full bg-amber-100 border border-amber-200 px-2 py-0.5 text-[10px] font-semibold text-amber-800">
                        Còn {it.daysLeft} ngày
                      </span>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-slate-200 bg-slate-50 px-4 py-2.5">
          {mode === 'popup' && (
            <button
              type="button"
              onClick={() => {
                setOpen(false);
                router.push('/load-plan');
              }}
              className="inline-flex items-center gap-1.5 rounded-lg bg-blue-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-blue-700"
            >
              <ExternalLink className="w-3.5 h-3.5" /> Mở Load Plan
            </button>
          )}
          <button
            type="button"
            onClick={() => setOpen(false)}
            className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100"
          >
            Đóng
          </button>
        </div>
      </div>
    </div>
  );

  if (mode === 'banner') {
    return (
      <>
        <div className="flex-1 min-w-[260px] flex flex-col gap-1.5">
          {lpItems.length > 0 && (
            <button
              type="button"
              onClick={() => {
                setActiveTab('lp');
                setOpen(true);
              }}
              className="w-full flex items-center justify-between gap-2 rounded-lg border border-red-300 bg-red-50 px-3 py-1.5 text-left text-xs text-red-700 animate-pulse hover:animate-none hover:bg-red-100 transition"
            >
              <span className="inline-flex items-center gap-1.5 font-semibold">
                <AlertTriangle className="w-4 h-4 shrink-0 text-red-600" />
                <span>
                  Cảnh báo Load Plan: Có <b>{lpItems.length}</b> PO/FPO khách hàng <b>ON</b> ({lpOrderTypes}) chưa có thông tin Load Plan
                   {lpStatusText}!
                </span>
              </span>
              <span className="inline-flex items-center gap-1 shrink-0 rounded bg-red-600 px-2 py-0.5 text-[11px] font-bold text-white">
                <Clock className="w-3 h-3" /> Xem chi tiết
              </span>
            </button>
          )}
          {vbItems.length > 0 && (
            <button
              type="button"
              onClick={() => {
                setActiveTab('vb');
                setOpen(true);
              }}
              className="w-full flex items-center justify-between gap-2 rounded-lg border border-amber-300 bg-amber-50 px-3 py-1.5 text-left text-xs text-amber-800 animate-pulse hover:animate-none hover:bg-amber-100 transition"
            >
              <span className="inline-flex items-center gap-1.5 font-semibold">
                <AlertTriangle className="w-4 h-4 shrink-0 text-amber-600" />
                <span>
                  Cảnh báo Vendor Booking: Có <b>{vbItems.length}</b> PO/FPO khách hàng <b>ON</b> ({vbOrderTypes}) chưa có trạng thái BOOKED
                   {vbStatusText}!
                </span>
              </span>
              <span className="inline-flex items-center gap-1 shrink-0 rounded bg-amber-600 px-2 py-0.5 text-[11px] font-bold text-white">
                <Clock className="w-3 h-3" /> Xem chi tiết
              </span>
            </button>
          )}
        </div>
        {open && renderModal()}
      </>
    );
  }

  return open ? renderModal() : null;
}
