'use client';

import React, { useCallback, useEffect, useState } from 'react';
import Link from 'next/link';
import { RefreshCw, Database, Cloud, GitBranch, ArrowLeft, Users } from 'lucide-react';

interface TableStat {
  table_name: string;
  row_count: number;
  total_bytes: number;
}

interface SystemUsageResponse {
  checkedAt: string;
  supabase: {
    ok: boolean;
    error?: string;
    dbUsedBytes?: number;
    dbLimitBytes?: number;
    dbPct?: number;
    storageUsedBytes?: number;
    storageLimitBytes?: number;
    storagePct?: number;
    tables?: TableStat[];
  };
  github: {
    ok: boolean;
    error?: string;
    repo?: string;
    isPrivate?: boolean;
    repoUsedBytes?: number;
    repoLimitBytes?: number;
    repoPct?: number;
    defaultBranch?: string;
    pushedAt?: string;
    rateRemaining?: number;
    rateLimit?: number;
  };
  vercel: {
    ok: boolean;
    error?: string;
    deploymentsLast24h?: number;
    deployLimitPerDay?: number;
    deployPct?: number;
    latestState?: string;
    latestUrl?: string;
    latestCreatedAt?: string | null;
    bandwidthLimitGb?: number;
  };
}

function fmtBytes(bytes = 0): string {
  if (bytes >= 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
  if (bytes >= 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  if (bytes >= 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${bytes} B`;
}

function barColor(pct = 0): string {
  if (pct >= 90) return 'bg-red-500';
  if (pct >= 70) return 'bg-amber-500';
  return 'bg-emerald-500';
}

export default function AdminSystemUsagePage() {
  const [data, setData] = useState<SystemUsageResponse | null>(null);
  const [loading, setLoading] = useState(true);

  const loadUsage = useCallback(async () => {
    setLoading(true);
    try {
      const res = await fetch('/api/admin/system-usage', { cache: 'no-store' });
      const json = (await res.json()) as SystemUsageResponse;
      setData(json);
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    void loadUsage();
  }, [loadUsage]);

  const sb = data?.supabase;
  const gh = data?.github;
  const vc = data?.vercel;

  return (
    <div className="min-h-screen bg-slate-50 p-4 md:p-6">
      <div className="max-w-7xl mx-auto space-y-5">
        {/* Header */}
        <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-4 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h1 className="text-xl font-bold text-slate-900">Hạ tầng &amp; Quota (Free Tier Monitor)</h1>
            <p className="text-xs text-slate-500 mt-0.5">
              Theo dõi dung lượng dữ liệu và lưu lượng còn lại trên Supabase, Vercel và GitHub
              {data?.checkedAt ? ` • Cập nhật: ${new Date(data.checkedAt).toLocaleString('vi-VN')}` : ''}
            </p>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => void loadUsage()}
              disabled={loading}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-medium hover:bg-blue-700 disabled:opacity-50"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${loading ? 'animate-spin' : ''}`} />
              Làm mới
            </button>
            <Link
              href="/admin/users"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-medium hover:bg-slate-50"
            >
              <Users className="w-3.5 h-3.5" />
              Quản trị User
            </Link>
            <Link
              href="/"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-medium hover:bg-slate-50"
            >
              <ArrowLeft className="w-3.5 h-3.5" />
              Trang chủ
            </Link>
          </div>
        </div>

        {/* 3 Cards */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
          {/* SUPABASE */}
          <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-4 space-y-4">
            <div className="flex items-center gap-2 text-slate-900 font-bold text-sm">
              <Database className="w-4 h-4 text-emerald-600" />
              Supabase (Free Tier)
            </div>
            {sb?.ok ? (
              <div className="space-y-3 text-xs">
                <div>
                  <div className="flex justify-between mb-1">
                    <span className="text-slate-600">Database</span>
                    <span className="font-semibold text-slate-900">
                      {fmtBytes(sb.dbUsedBytes)} / {fmtBytes(sb.dbLimitBytes)} ({sb.dbPct}%)
                    </span>
                  </div>
                  <div className="h-2 rounded-full bg-slate-100 overflow-hidden">
                    <div className={`h-full ${barColor(sb.dbPct)}`} style={{ width: `${sb.dbPct}%` }} />
                  </div>
                  <div className="text-[11px] text-slate-500 mt-0.5">
                    Còn lại: {fmtBytes(Math.max(0, (sb.dbLimitBytes || 0) - (sb.dbUsedBytes || 0)))}
                  </div>
                </div>

                <div>
                  <div className="flex justify-between mb-1">
                    <span className="text-slate-600">Storage (File)</span>
                    <span className="font-semibold text-slate-900">
                      {fmtBytes(sb.storageUsedBytes)} / {fmtBytes(sb.storageLimitBytes)} ({sb.storagePct}%)
                    </span>
                  </div>
                  <div className="h-2 rounded-full bg-slate-100 overflow-hidden">
                    <div
                      className={`h-full ${barColor(sb.storagePct)}`}
                      style={{ width: `${sb.storagePct}%` }}
                    />
                  </div>
                  <div className="text-[11px] text-slate-500 mt-0.5">
                    Còn lại:{' '}
                    {fmtBytes(Math.max(0, (sb.storageLimitBytes || 0) - (sb.storageUsedBytes || 0)))}
                  </div>
                </div>
              </div>
            ) : (
              <p className="text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded-lg p-2.5">
                {sb?.error || 'Đang tải...'}
              </p>
            )}
          </div>

          {/* VERCEL */}
          <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-4 space-y-4">
            <div className="flex items-center gap-2 text-slate-900 font-bold text-sm">
              <Cloud className="w-4 h-4 text-slate-900" />
              Vercel (Hobby Free)
            </div>
            {vc?.ok ? (
              <div className="space-y-3 text-xs">
                <div>
                  <div className="flex justify-between mb-1">
                    <span className="text-slate-600">Deployments (24h qua)</span>
                    <span className="font-semibold text-slate-900">
                      {vc.deploymentsLast24h} / {vc.deployLimitPerDay} ({vc.deployPct}%)
                    </span>
                  </div>
                  <div className="h-2 rounded-full bg-slate-100 overflow-hidden">
                    <div className={`h-full ${barColor(vc.deployPct)}`} style={{ width: `${vc.deployPct}%` }} />
                  </div>
                  <div className="text-[11px] text-slate-500 mt-0.5">
                    Còn lại: {Math.max(0, (vc.deployLimitPerDay || 100) - (vc.deploymentsLast24h || 0))} lượt / ngày
                  </div>
                </div>
                <div className="bg-slate-50 rounded-lg p-2.5 space-y-1 text-[11px] text-slate-600">
                  <div>
                    Trạng thái deploy mới nhất:{' '}
                    <span className="font-semibold text-slate-900">{vc.latestState}</span>
                  </div>
                  <div>Giới hạn Bandwidth gói Free: {vc.bandwidthLimitGb} GB / tháng</div>
                  {vc.latestCreatedAt && (
                    <div>Deploy lúc: {new Date(vc.latestCreatedAt).toLocaleString('vi-VN')}</div>
                  )}
                </div>
              </div>
            ) : (
              <p className="text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded-lg p-2.5">
                {vc?.error || 'Đang tải...'}
              </p>
            )}
          </div>

          {/* GITHUB */}
          <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-4 space-y-4">
            <div className="flex items-center gap-2 text-slate-900 font-bold text-sm">
              <GitBranch className="w-4 h-4 text-blue-600" />
              GitHub ({gh?.repo || 'mrhoang259/shipping-portal'})
            </div>
            {gh?.ok ? (
              <div className="space-y-3 text-xs">
                <div>
                  <div className="flex justify-between mb-1">
                    <span className="text-slate-600">Dung lượng Repo</span>
                    <span className="font-semibold text-slate-900">
                      {fmtBytes(gh.repoUsedBytes)} / {fmtBytes(gh.repoLimitBytes)} ({gh.repoPct}%)
                    </span>
                  </div>
                  <div className="h-2 rounded-full bg-slate-100 overflow-hidden">
                    <div className={`h-full ${barColor(gh.repoPct)}`} style={{ width: `${gh.repoPct}%` }} />
                  </div>
                  <div className="text-[11px] text-slate-500 mt-0.5">
                    Còn lại (khuyến nghị):{' '}
                    {fmtBytes(Math.max(0, (gh.repoLimitBytes || 0) - (gh.repoUsedBytes || 0)))}
                  </div>
                </div>
                <div className="bg-slate-50 rounded-lg p-2.5 space-y-1 text-[11px] text-slate-600">
                  <div>
                    Loại repo:{' '}
                    <span className="font-semibold text-slate-900">{gh.isPrivate ? 'Private' : 'Public'}</span>
                  </div>
                  <div>
                    API Rate limit còn lại:{' '}
                    <span className="font-semibold text-slate-900">
                      {gh.rateRemaining} / {gh.rateLimit}
                    </span>
                  </div>
                  {gh.pushedAt && (
                    <div>Push gần nhất: {new Date(gh.pushedAt).toLocaleString('vi-VN')}</div>
                  )}
                </div>
              </div>
            ) : (
              <p className="text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded-lg p-2.5">
                {gh?.error || 'Đang tải...'}
              </p>
            )}
          </div>
        </div>

        {/* Chi tiết các bảng trong Supabase */}
        <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
          <div className="p-4 border-b border-slate-200">
            <h2 className="text-sm font-bold text-slate-900">Chi tiết dung lượng từng bảng trong Supabase</h2>
            <p className="text-xs text-slate-500">Số dòng ước tính (live rows) và tổng dung lượng bao gồm index</p>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs text-left">
              <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                <tr>
                  <th className="py-2.5 px-4 font-semibold">Tên bảng (Table)</th>
                  <th className="py-2.5 px-4 font-semibold text-right">Số dòng hiện tại</th>
                  <th className="py-2.5 px-4 font-semibold text-right">Dung lượng</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {(sb?.tables || []).length === 0 ? (
                  <tr>
                    <td colSpan={3} className="py-6 text-center text-slate-400">
                      {sb?.ok ? 'Chưa có dữ liệu bảng.' : 'Hãy chạy hàm SQL get_admin_system_stats() trong Supabase.'}
                    </td>
                  </tr>
                ) : (
                  (sb?.tables || []).map((t) => (
                    <tr key={t.table_name} className="hover:bg-slate-50">
                      <td className="py-2 px-4 font-mono text-slate-800">{t.table_name}</td>
                      <td className="py-2 px-4 text-right font-medium text-slate-900">
                        {Number(t.row_count || 0).toLocaleString('vi-VN')}
                      </td>
                      <td className="py-2 px-4 text-right text-slate-700">{fmtBytes(t.total_bytes)}</td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );
}
