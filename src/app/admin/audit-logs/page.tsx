'use client';

import React, { useEffect, useMemo, useState } from 'react';
import Link from 'next/link';
import { supabase } from '@/lib/supabase';
import { useAuth } from '@/components/AuthProvider';

interface AuditLogRow {
  id: string;
  created_at: string;
  module: string | null;
  user_email: string | null;
  action: string;
  target_ref: string | null;
  field_name: string | null;
  old_value: string | null;
  new_value: string | null;
  details: Record<string, unknown> | null;
}

const MODULE_LABELS: Record<string, string> = {
  ALL: 'Tất cả module',
  auth: 'Đăng nhập / Auth',
  load_plan: 'Load Plan',
  orders_summary: 'Orders Summary',
  packing_list: 'Packing List',
  delivery_note: 'Delivery Note',
  equipment_inspection: 'Equipment Inspection (EIR)',
  seal_verification: 'Seal Verification',
  shipment_tracking: 'Shipment Tracking',
  admin_users: 'Admin / Users',
  system: 'System',
};

const ACTION_BADGE: Record<string, { label: string; cls: string }> = {
  login: { label: 'Đăng nhập', cls: 'bg-green-100 text-green-800 border-green-200' },
  logout: { label: 'Đăng xuất', cls: 'bg-slate-200 text-slate-800 border-slate-300' },
  insert: { label: 'Thêm mới (DB)', cls: 'bg-teal-100 text-teal-800 border-teal-200' },
  update: { label: 'Cập nhật (DB)', cls: 'bg-sky-100 text-sky-800 border-sky-200' },
  archive: { label: 'Lưu trữ', cls: 'bg-amber-100 text-amber-800 border-amber-200' },
  unarchive: { label: 'Khôi phục', cls: 'bg-emerald-100 text-emerald-800 border-emerald-200' },
  edit_cell: { label: 'Sửa ô', cls: 'bg-blue-100 text-blue-800 border-blue-200' },
  bulk_edit: { label: 'Sửa hàng loạt', cls: 'bg-indigo-100 text-indigo-800 border-indigo-200' },
  import: { label: 'Import Excel', cls: 'bg-purple-100 text-purple-800 border-purple-200' },
  create: { label: 'Tạo mới', cls: 'bg-cyan-100 text-cyan-800 border-cyan-200' },
  create_load_plan: { label: 'Tạo Load Plan', cls: 'bg-cyan-100 text-cyan-800 border-cyan-200' },
  delete: { label: 'Xóa', cls: 'bg-rose-100 text-rose-800 border-rose-200' },
  permission_change: { label: 'Phân quyền', cls: 'bg-fuchsia-100 text-fuchsia-800 border-fuchsia-200' },
  save_state: { label: 'Lưu trạng thái', cls: 'bg-slate-100 text-slate-700 border-slate-200' },
};

export default function AdminAuditLogsPage() {
  const { loading: authLoading, hasPermission, isAdmin } = useAuth();
  const canView = isAdmin || hasPermission('admin_users', 'view');
  const [logs, setLogs] = useState<AuditLogRow[]>([]);
  const [detailLog, setDetailLog] = useState<AuditLogRow | null>(null);
  const [loading, setLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [moduleFilter, setModuleFilter] = useState('ALL');
  const [actionFilter, setActionFilter] = useState('ALL');
  const [searchText, setSearchText] = useState('');

  const fetchLogs = async () => {
    setLoading(true);
    setErrorMsg(null);
    try {
      let query = supabase
        .from('load_plan_audit_logs')
        .select('id, created_at, module, user_email, action, target_ref, field_name, old_value, new_value, details')
        .order('created_at', { ascending: false })
        .limit(500);

      if (moduleFilter !== 'ALL') query = query.eq('module', moduleFilter);
      if (actionFilter !== 'ALL') query = query.eq('action', actionFilter);

      const { data, error } = await query;
      if (error) {
        setErrorMsg(error.message);
        setLogs([]);
      } else {
        setLogs((data as AuditLogRow[]) || []);
      }
    } catch (err: any) {
      setErrorMsg(err?.message || 'Không thể tải lịch sử hệ thống.');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (canView) void fetchLogs();
  }, [canView, moduleFilter, actionFilter]);

  if (authLoading) {
    return <main className="mx-auto max-w-7xl px-4 py-12 text-center text-sm text-slate-500">Đang kiểm tra quyền truy cập...</main>;
  }

  if (!canView) {
    return (
      <main className="mx-auto max-w-lg px-4 py-16 text-center">
        <h1 className="text-lg font-bold text-red-600">Không có quyền truy cập</h1>
        <p className="mt-2 text-sm text-slate-600">Chỉ quản trị viên mới được phép xem nhật ký hệ thống.</p>
        <Link href="/dashboard" className="mt-4 inline-block rounded-lg border border-slate-300 px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50">Quay lại Dashboard</Link>
      </main>
    );
  }

  const filteredLogs = useMemo(() => {
    const q = searchText.trim().toLowerCase();
    if (!q) return logs;
    return logs.filter((r) =>
      [r.user_email, r.module, r.action, r.target_ref, r.field_name, r.old_value, r.new_value]
        .filter(Boolean)
        .some((v) => String(v).toLowerCase().includes(q))
    );
  }, [logs, searchText]);

  const formatTime = (iso: string) => {
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return iso;
    return d.toLocaleString('vi-VN', {
      day: '2-digit',
      month: '2-digit',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
    });
  };

  return (
    <main className="mx-auto max-w-7xl px-4 py-6 sm:px-6">
      {/* Header */}
      <div className="mb-5 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-2xl font-bold text-slate-900">Nhật ký hệ thống (System Audit Log)</h1>
          <p className="mt-1 text-sm text-slate-500">
            Theo dõi toàn bộ thao tác của người dùng trên tất cả module trong shipping-portal (tối đa 500 bản ghi gần nhất).
          </p>
        </div>
        <div className="flex items-center gap-2">
          <Link
            href="/admin/users"
            className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
          >
            ← Quản lý User
          </Link>
          <button
            type="button"
            onClick={() => void fetchLogs()}
            className="rounded-lg bg-blue-600 px-3 py-2 text-xs font-semibold text-white hover:bg-blue-700"
          >
            Làm mới
          </button>
        </div>
      </div>

      {/* Filters */}
      <div className="mb-4 flex flex-wrap items-center gap-3 rounded-xl border border-slate-200 bg-white p-3 shadow-sm">
        <select
          value={moduleFilter}
          onChange={(e) => setModuleFilter(e.target.value)}
          className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs text-slate-800 focus:border-blue-500 focus:outline-none"
        >
          {Object.entries(MODULE_LABELS).map(([k, label]) => (
            <option key={k} value={k}>{label}</option>
          ))}
        </select>

        <select
          value={actionFilter}
          onChange={(e) => setActionFilter(e.target.value)}
          className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs text-slate-800 focus:border-blue-500 focus:outline-none"
        >
          <option value="ALL">Tất cả hành động</option>
          {Object.entries(ACTION_BADGE).map(([k, v]) => (
            <option key={k} value={k}>{v.label}</option>
          ))}
        </select>

        <input
          type="text"
          value={searchText}
          onChange={(e) => setSearchText(e.target.value)}
          placeholder="Tìm theo email, invoice, PO, cột, giá trị..."
          className="min-w-[240px] flex-1 rounded-lg border border-slate-300 px-3 py-1.5 text-xs text-slate-800 focus:border-blue-500 focus:outline-none"
        />

        <span className="text-xs font-medium text-slate-500">
          {filteredLogs.length} bản ghi
        </span>
      </div>

      {/* Table */}
      <div className="overflow-hidden rounded-xl border border-slate-200 bg-white shadow-sm">
        {loading ? (
          <div className="py-12 text-center text-sm text-slate-500">Đang tải nhật ký hệ thống...</div>
        ) : errorMsg ? (
          <div className="m-4 rounded-lg border border-red-200 bg-red-50 p-4 text-sm text-red-700">
            Lỗi tải dữ liệu: {errorMsg}
          </div>
        ) : filteredLogs.length === 0 ? (
          <div className="py-12 text-center text-sm text-slate-500">Chưa có thao tác nào phù hợp.</div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                  <th className="px-3 py-2.5 font-semibold">Thời gian</th>
                  <th className="px-3 py-2.5 font-semibold">Module</th>
                  <th className="px-3 py-2.5 font-semibold">Người thực hiện</th>
                  <th className="px-3 py-2.5 font-semibold">Hành động</th>
                  <th className="px-3 py-2.5 font-semibold">Đối tượng</th>
                  <th className="px-3 py-2.5 font-semibold">Cột / Chi tiết</th>
                  <th className="px-3 py-2.5 font-semibold">Cũ → Mới</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredLogs.map((row) => {
                  const modKey = row.module || 'load_plan';
                  const badge = ACTION_BADGE[row.action] || {
                    label: row.action,
                    cls: 'bg-slate-100 text-slate-700 border-slate-200',
                  };
                  return (
                    <tr key={row.id} className="hover:bg-slate-50">
                      <td className="whitespace-nowrap px-3 py-2 text-slate-600">
                        {formatTime(row.created_at)}
                      </td>
                      <td className="whitespace-nowrap px-3 py-2 font-medium text-slate-700">
                        {MODULE_LABELS[modKey] || modKey}
                      </td>
                      <td className="px-3 py-2 font-medium text-slate-800">
                        {row.user_email || 'unknown'}
                      </td>
                      <td className="px-3 py-2">
                        <span className={`inline-block rounded-full border px-2 py-0.5 text-[11px] font-semibold ${badge.cls}`}>
                          {badge.label}
                        </span>
                      </td>
                      <td className="px-3 py-2 text-slate-700">
                        {Array.isArray(row.details?.deletedRows) && (row.details.deletedRows as Array<Record<string, unknown>>).length > 0 ? (
                          <button
                            type="button"
                            onClick={() => setDetailLog(row)}
                            className="font-medium text-blue-600 underline hover:text-blue-800 cursor-pointer"
                            title="Bấm để xem chi tiết các dòng đã xóa"
                          >
                            {row.target_ref || `${(row.details.deletedRows as Array<Record<string, unknown>>).length} rows`}
                          </button>
                        ) : (
                          row.target_ref || '—'
                        )}
                      </td>
                      <td className="px-3 py-2 text-slate-600">
                        {row.field_name ||
                          (row.details && typeof row.details.reason === 'string'
                            ? `Lý do: ${row.details.reason}`
                            : '—')}
                      </td>
                      <td className="max-w-xs truncate px-3 py-2 text-slate-600">
                        {row.old_value || row.new_value ? (
                          <span>
                            <span className="text-slate-400">{row.old_value ?? '(trống)'}</span>
                            {' → '}
                            <span className="font-medium text-slate-900">{row.new_value ?? '(trống)'}</span>
                          </span>
                        ) : (
                          '—'
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>
      {detailLog && (
        <div
          className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/60 p-4"
          onClick={() => setDetailLog(null)}
        >
          <div
            className="w-full max-w-4xl max-h-[85vh] flex flex-col rounded-xl bg-white shadow-2xl border border-slate-200 overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 bg-slate-50">
              <div>
                <h3 className="text-sm font-bold text-slate-900">
                  Chi tiết các dòng Load Plan đã xóa ({Array.isArray(detailLog.details?.deletedRows) ? detailLog.details.deletedRows.length : 0} dòng)
                </h3>
                <p className="text-xs text-slate-600 mt-0.5">
                  Người thực hiện: <span className="font-medium">{detailLog.user_email || '—'}</span>
                  {' · '}Thời gian: <span className="font-medium">{formatTime(detailLog.created_at)}</span>
                  {typeof detailLog.details?.reason === 'string' && detailLog.details.reason ? (
                    <>
                      {' · '}Lý do: <span className="font-semibold text-rose-700">{detailLog.details.reason}</span>
                    </>
                  ) : null}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setDetailLog(null)}
                className="px-2.5 py-1 text-xs font-medium rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-100 cursor-pointer"
              >
                Đóng
              </button>
            </div>
            <div className="overflow-auto flex-1 p-4">
              <table className="w-full text-xs border-collapse">
                <thead className="sticky top-0 bg-slate-100 text-slate-700">
                  <tr>
                    <th className="px-2.5 py-2 border border-slate-200 text-center font-semibold w-12">STT</th>
                    <th className="px-2.5 py-2 border border-slate-200 text-left font-semibold">Factory PO</th>
                    <th className="px-2.5 py-2 border border-slate-200 text-left font-semibold">PO Number</th>
                    <th className="px-2.5 py-2 border border-slate-200 text-left font-semibold">Invoice</th>
                    <th className="px-2.5 py-2 border border-slate-200 text-center font-semibold">Equip type</th>
                    <th className="px-2.5 py-2 border border-slate-200 text-right font-semibold">QTY (prs)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {((detailLog.details?.deletedRows as Array<Record<string, unknown>>) || []).map((dr, idx) => (
                    <tr key={idx} className="hover:bg-slate-50">
                      <td className="px-2.5 py-1.5 border border-slate-200 text-center text-slate-500">{idx + 1}</td>
                      <td className="px-2.5 py-1.5 border border-slate-200 font-medium text-slate-900">{String(dr.fpo || '—')}</td>
                      <td className="px-2.5 py-1.5 border border-slate-200 text-slate-700">{String(dr.po || '—')}</td>
                      <td className="px-2.5 py-1.5 border border-slate-200 text-slate-700">{String(dr.invoice || '—')}</td>
                      <td className="px-2.5 py-1.5 border border-slate-200 text-center text-slate-700">{String(dr.equip_type || '—')}</td>
                      <td className="px-2.5 py-1.5 border border-slate-200 text-right tabular-nums text-slate-900">
                        {Number(dr.qty || 0).toLocaleString('en-US')}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}
    </main>
  );
}