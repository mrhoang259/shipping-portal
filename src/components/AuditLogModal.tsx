'use client';

import React, { useEffect, useState } from 'react';
import { supabase } from '@/lib/supabase';

interface AuditLogRow {
  id: string;
  created_at: string;
  user_email: string | null;
  action: string;
  target_ref: string | null;
  field_name: string | null;
  old_value: string | null;
  new_value: string | null;
  details: Record<string, unknown> | null;
}

interface AuditLogModalProps {
  open: boolean;
  onClose: () => void;
  isVi?: boolean;
}

const ACTION_BADGE: Record<string, { label: string; cls: string }> = {
  archive: { label: 'Lưu trữ', cls: 'bg-amber-100 text-amber-800 border-amber-200' },
  unarchive: { label: 'Khôi phục', cls: 'bg-emerald-100 text-emerald-800 border-emerald-200' },
  edit_cell: { label: 'Sửa ô', cls: 'bg-blue-100 text-blue-800 border-blue-200' },
  bulk_edit: { label: 'Sửa hàng loạt', cls: 'bg-indigo-100 text-indigo-800 border-indigo-200' },
  import: { label: 'Import Excel', cls: 'bg-purple-100 text-purple-800 border-purple-200' },
  create_load_plan: { label: 'Tạo Load Plan', cls: 'bg-cyan-100 text-cyan-800 border-cyan-200' },
  save_state: { label: 'Lưu trạng thái', cls: 'bg-slate-100 text-slate-700 border-slate-200' },
};

export default function AuditLogModal({ open, onClose, isVi = true }: AuditLogModalProps) {
  const [logs, setLogs] = useState<AuditLogRow[]>([]);
  const [loading, setLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [actionFilter, setActionFilter] = useState<string>('ALL');

  const fetchLogs = async () => {
    setLoading(true);
    setErrorMsg(null);
    try {
      let query = supabase
        .from('load_plan_audit_logs')
        .select('id, created_at, user_email, action, target_ref, field_name, old_value, new_value, details')
        .order('created_at', { ascending: false })
        .limit(200);

      if (actionFilter !== 'ALL') {
        query = query.eq('action', actionFilter);
      }

      const { data, error } = await query;
      if (error) {
        setErrorMsg(error.message);
        setLogs([]);
      } else {
        setLogs((data as AuditLogRow[]) || []);
      }
    } catch (err: any) {
      setErrorMsg(err?.message || 'Không thể tải lịch sử thao tác.');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (open) {
      void fetchLogs();
    }
  }, [open, actionFilter]);

  if (!open) return null;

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
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4">
      <div className="flex max-h-[88vh] w-full max-w-5xl flex-col rounded-2xl bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div>
            <h2 className="text-lg font-bold text-slate-900">
              {isVi ? 'Lịch sử thao tác (Audit Log)' : 'Audit Log'}
            </h2>
            <p className="text-xs text-slate-500">
              {isVi
                ? 'Hiển thị tối đa 200 thao tác gần nhất trên Load Plan từ Supabase'
                : 'Showing latest 200 Load Plan actions from Supabase'}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg px-2.5 py-1 text-slate-500 hover:bg-slate-100 hover:text-slate-800"
          >
            ✕
          </button>
        </div>

        {/* Filter bar */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 bg-slate-50 px-6 py-3">
          <div className="flex items-center gap-2">
            <span className="text-xs font-medium text-slate-600">
              {isVi ? 'Hành động:' : 'Action:'}
            </span>
            <select
              value={actionFilter}
              onChange={(e) => setActionFilter(e.target.value)}
              className="rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs text-slate-800 focus:border-blue-500 focus:outline-none"
            >
              <option value="ALL">{isVi ? 'Tất cả' : 'All'}</option>
              <option value="archive">{isVi ? 'Lưu trữ' : 'Archive'}</option>
              <option value="unarchive">{isVi ? 'Khôi phục' : 'Unarchive'}</option>
              <option value="edit_cell">{isVi ? 'Sửa ô' : 'Edit cell'}</option>
              <option value="bulk_edit">{isVi ? 'Sửa hàng loạt' : 'Bulk edit'}</option>
              <option value="import">Import Excel</option>
              <option value="create_load_plan">{isVi ? 'Tạo Load Plan' : 'Create Load Plan'}</option>
            </select>
          </div>
          <button
            type="button"
            onClick={() => void fetchLogs()}
            className="rounded-lg border border-slate-300 bg-white px-3 py-1 text-xs font-medium text-slate-700 hover:bg-slate-100"
          >
            {isVi ? 'Làm mới' : 'Refresh'}
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-auto p-6">
          {loading ? (
            <div className="py-12 text-center text-sm text-slate-500">
              {isVi ? 'Đang tải lịch sử...' : 'Loading logs...'}
            </div>
          ) : errorMsg ? (
            <div className="rounded-lg border border-red-200 bg-red-50 p-4 text-sm text-red-700">
              {isVi ? 'Lỗi tải dữ liệu: ' : 'Error loading logs: '}
              {errorMsg}
            </div>
          ) : logs.length === 0 ? (
            <div className="py-12 text-center text-sm text-slate-500">
              {isVi ? 'Chưa có thao tác nào được ghi nhận.' : 'No audit logs recorded yet.'}
            </div>
          ) : (
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                  <th className="px-3 py-2 font-semibold">{isVi ? 'Thời gian' : 'Time'}</th>
                  <th className="px-3 py-2 font-semibold">{isVi ? 'Người thực hiện' : 'User'}</th>
                  <th className="px-3 py-2 font-semibold">{isVi ? 'Hành động' : 'Action'}</th>
                  <th className="px-3 py-2 font-semibold">{isVi ? 'Đối tượng' : 'Target'}</th>
                  <th className="px-3 py-2 font-semibold">{isVi ? 'Cột / Chi tiết' : 'Field / Details'}</th>
                  <th className="px-3 py-2 font-semibold">{isVi ? 'Cũ → Mới' : 'Old → New'}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {logs.map((row) => {
                  const badge = ACTION_BADGE[row.action] || {
                    label: row.action,
                    cls: 'bg-slate-100 text-slate-700 border-slate-200',
                  };
                  return (
                    <tr key={row.id} className="hover:bg-slate-50">
                      <td className="whitespace-nowrap px-3 py-2 text-slate-600">
                        {formatTime(row.created_at)}
                      </td>
                      <td className="px-3 py-2 font-medium text-slate-800">
                        {row.user_email || 'unknown'}
                      </td>
                      <td className="px-3 py-2">
                        <span
                          className={`inline-block rounded-full border px-2 py-0.5 text-[11px] font-semibold ${badge.cls}`}
                        >
                          {badge.label}
                        </span>
                      </td>
                      <td className="px-3 py-2 text-slate-700">{row.target_ref || '—'}</td>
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
                            <span className="font-medium text-slate-900">
                              {row.new_value ?? '(trống)'}
                            </span>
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
          )}
        </div>

        {/* Footer */}
        <div className="flex justify-end border-t border-slate-200 px-6 py-3">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg border border-slate-300 px-4 py-1.5 text-sm font-medium text-slate-700 hover:bg-slate-50"
          >
            {isVi ? 'Đóng' : 'Close'}
          </button>
        </div>
      </div>
    </div>
  );
}