'use client';

import { useEffect, useState } from 'react';

export interface PdfWakeupNotice {
  title?: string;
  message: string;
  countdownSeconds?: number;
}

export default function PdfWakeupModal({
  notice,
  onClose,
}: {
  notice: PdfWakeupNotice | null;
  onClose: () => void;
}) {
  const initial = notice?.countdownSeconds ?? 10;
  const [left, setLeft] = useState(initial);

  useEffect(() => {
    if (!notice) return;
    setLeft(notice.countdownSeconds ?? 10);
    const timer = setInterval(() => {
      setLeft((prev) => {
        if (prev <= 1) {
          clearInterval(timer);
          return 0;
        }
        return prev - 1;
      });
    }, 1000);
    return () => clearInterval(timer);
  }, [notice]);

  if (!notice) return null;
  const pct = initial > 0 ? Math.round(((initial - left) / initial) * 100) : 100;

  return (
    <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/45 backdrop-blur-[2px] p-4">
      <div className="w-full max-w-md rounded-xl border border-slate-200 bg-white shadow-2xl overflow-hidden">
        <div className="flex items-center gap-3 px-5 py-4 bg-gradient-to-r from-sky-50 to-blue-50 border-b border-blue-100">
          <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-full bg-blue-100 text-blue-600 text-lg font-bold">
            {left > 0 ? left : '✓'}
          </div>
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              {notice.title || 'Hệ thống đang khởi động máy chủ PDF'}
            </h3>
            <p className="text-xs text-blue-700 mt-0.5">
              {left > 0
                ? `Vui lòng chờ khoảng ${left} giây rồi thao tác lại`
                : 'Đã sẵn sàng — anh/chị có thể bấm xuất PDF lại ngay'}
            </p>
          </div>
        </div>

        <div className="px-5 py-4 space-y-3">
          <p className="text-sm text-slate-600 leading-relaxed">{notice.message}</p>
          <div className="h-1.5 w-full rounded-full bg-slate-100 overflow-hidden">
            <div
              className="h-full rounded-full bg-blue-500 transition-all duration-1000 ease-linear"
              style={{ width: `${pct}%` }}
            />
          </div>
        </div>

        <div className="flex justify-end gap-2 px-5 py-3 bg-slate-50 border-t border-slate-100">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg bg-blue-600 px-4 py-2 text-sm font-medium text-white hover:bg-blue-700 transition cursor-pointer"
          >
            {left > 0 ? `Đã hiểu (${left}s)` : 'Đóng & thử lại'}
          </button>
        </div>
      </div>
    </div>
  );
}
