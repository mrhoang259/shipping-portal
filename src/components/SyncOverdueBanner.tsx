'use client';
import React, { useState } from 'react';

export interface OverdueSyncItem {
  po: string;
  invoice?: string;
  refDate: string;
  daysOverdue: number;
  reason: string;
}

export default function SyncOverdueBanner({
  title,
  items,
}: {
  title: string;
  items: OverdueSyncItem[];
}) {
  const [expanded, setExpanded] = useState(false);
  if (!items || items.length === 0) return null;

  return (
    <div className="mb-3 rounded-lg border border-red-300 bg-red-50 px-4 py-2.5 text-sm text-red-900 shadow-sm">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-2 font-semibold">
          <span className="inline-flex h-5 w-5 items-center justify-center rounded-full bg-red-600 text-xs font-bold text-white">!</span>
          <span>
            {title}: Có <span className="underline">{items.length}</span> PO quá 2 ngày chưa SYNC (Yes)
          </span>
        </div>
        <button
          type="button"
          onClick={() => setExpanded((v) => !v)}
          className="rounded border border-red-400 bg-white px-2.5 py-1 text-xs font-medium text-red-700 hover:bg-red-100"
        >
          {expanded ? 'Thu gọn danh sách' : 'Xem chi tiết'}
        </button>
      </div>
      {expanded && (
        <div className="mt-2 max-h-40 overflow-y-auto rounded border border-red-200 bg-white p-2 text-xs text-slate-800">
          <div className="flex flex-wrap gap-1.5">
            {items.map((it, idx) => (
              <span
                key={`${it.po}-${idx}`}
                className="inline-flex items-center gap-1 rounded bg-red-100 px-2 py-0.5 font-medium text-red-900"
                title={`${it.reason} (${it.refDate}) - quá ${it.daysOverdue} ngày`}
              >
                {it.po}
                {it.invoice ? ` (${it.invoice})` : ''}
                <span className="text-red-600">· {it.daysOverdue} ngày</span>
              </span>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}
