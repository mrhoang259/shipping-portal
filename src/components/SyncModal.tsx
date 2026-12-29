'use client';

import React, { useEffect, useState } from 'react';

export interface SyncModalProps {
  autoCloseSec?: number | null;
  open: boolean;
  mode: 'confirm_ls' | 'confirm_asp' | 'result';
  title: string;
  // Dùng cho confirm_ls / confirm_asp
  invoiceNo?: string;
  pos?: string[];
  defaultDate?: string;
  bookingNo?: string;
  recipient?: string;
  // Dùng cho result
  ok?: boolean;
  message?: string;
  output?: string;
  loading?: boolean;
  onClose: () => void;
  onConfirm?: (payload: { date: string; note: string }) => void;
}

export default function SyncModal({
  autoCloseSec,
  open,
  mode,
  title,
  invoiceNo,
  pos = [],
  defaultDate = '',
  bookingNo = '',
  recipient = 'ASP',
  ok = true,
  message = '',
  output = '',
  loading = false,
  onClose,
  onConfirm,
}: SyncModalProps) {
  const [dateVal, setDateVal] = useState(defaultDate);
  const [noteVal, setNoteVal] = useState('');
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    if (open) {
      setDateVal(defaultDate);
      setNoteVal('');
      setCopied(false);
    }
  }, [open, defaultDate]);

  if (!open) return null;

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(output || message);
      setCopied(true);
      setTimeout(() => setCopied(false), 1500);
    } catch {
      // ignore
    }
  };

  return (
    <div className="fixed inset-0 z-[100] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
      <div className="w-full max-w-lg rounded-2xl bg-white shadow-2xl border border-slate-200 overflow-hidden animate-in fade-in zoom-in-95 duration-150">
        {/* Header */}
        <div
          className={`px-5 py-3.5 flex items-center justify-between border-b ${
            mode === 'result'
              ? ok
                ? 'bg-emerald-50 border-emerald-200'
                : 'bg-rose-50 border-rose-200'
              : 'bg-slate-50 border-slate-200'
          }`}
        >
          <div className="flex items-center gap-2.5">
            <span
              className={`inline-flex w-2.5 h-2.5 rounded-full ${
                mode === 'result'
                  ? ok
                    ? 'bg-emerald-500'
                    : 'bg-rose-500'
                  : 'bg-indigo-500'
              }`}
            />
            <h3 className="text-sm font-bold text-slate-900">{title}</h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            disabled={loading}
            className="text-slate-400 hover:text-slate-700 text-lg leading-none px-1 cursor-pointer disabled:opacity-40"
          >
            ×
          </button>
        </div>

        {/* Body */}
        <div className="px-5 py-4 space-y-3 text-sm text-slate-700">
          {mode !== 'result' ? (
            <>
              <div className="rounded-xl bg-slate-50 border border-slate-200 p-3 space-y-1.5 text-xs">
                {invoiceNo && (
                  <div className="flex justify-between gap-2">
                    <span className="text-slate-500">Invoice:</span>
                    <span className="font-semibold text-slate-900">{invoiceNo}</span>
                  </div>
                )}
                <div className="flex justify-between gap-2">
                  <span className="text-slate-500">Số PO ({pos.length}):</span>
                  <span className="font-mono font-semibold text-slate-900 text-right break-all">
                    {pos.join(', ')}
                  </span>
                </div>
                {mode === 'confirm_ls' && bookingNo && (
                  <div className="flex justify-between gap-2">
                    <span className="text-slate-500">Booking no. (PTS#):</span>
                    <span className="font-mono font-semibold text-slate-900">{bookingNo}</span>
                  </div>
                )}
                {mode === 'confirm_asp' && (
                  <div className="flex justify-between gap-2">
                    <span className="text-slate-500">Recipient:</span>
                    <span className="font-semibold text-emerald-700">{recipient}</span>
                  </div>
                )}
              </div>

              <div className="grid grid-cols-1 gap-3">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    {mode === 'confirm_ls' ? 'Ship date (Exit Factory)' : 'Delivery date'}
                  </label>
                  <input
                    type="date"
                    value={dateVal}
                    onChange={(e) => setDateVal(e.target.value)}
                    disabled={mode === 'confirm_ls'}
                    className="w-full h-9 px-3 rounded-lg border border-slate-300 text-xs focus:outline-none focus:ring-2 focus:ring-emerald-500 disabled:bg-slate-100 disabled:text-slate-600"
                  />
                </div>

                {mode === 'confirm_asp' && (
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      Ghi chú (Note) — tùy chọn
                    </label>
                    <input
                      type="text"
                      value={noteVal}
                      onChange={(e) => setNoteVal(e.target.value)}
                      placeholder="Nhập ghi chú nếu có..."
                      className="w-full h-9 px-3 rounded-lg border border-slate-300 text-xs focus:outline-none focus:ring-2 focus:ring-emerald-500"
                    />
                  </div>
                )}
              </div>
            </>
          ) : (
            <>
              {message && (
                <p className={`text-xs font-medium ${ok ? 'text-emerald-800' : 'text-rose-700'}`}>
                  {message}
                </p>
              )}
              {output && (
                <pre className="max-h-60 overflow-auto rounded-xl bg-slate-900 text-slate-100 p-3 text-[11px] leading-relaxed font-mono whitespace-pre-wrap">
                  {output}
                </pre>
              )}
            </>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
          {mode === 'result' ? (
            <>
              {(output || message) && (
                <button
                  type="button"
                  onClick={handleCopy}
                  className="px-3 h-8 rounded-lg border border-slate-300 bg-white text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
                >
                  {copied ? 'Đã copy' : 'Copy log'}
                </button>
              )}
              <button
                type="button"
                onClick={onClose}
                className={`px-4 h-8 rounded-lg text-xs font-semibold text-white cursor-pointer ${
                  ok ? 'bg-emerald-600 hover:bg-emerald-700' : 'bg-rose-600 hover:bg-rose-700'
                }`}
              >
                {autoCloseSec != null ? `Đóng (${autoCloseSec}s)` : 'Đóng'}
              </button>
            </>
          ) : (
            <>
              <button
                type="button"
                onClick={onClose}
                disabled={loading}
                className="px-3.5 h-8 rounded-lg border border-slate-300 bg-white text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer disabled:opacity-40"
              >
                Huỷ
              </button>
              <button
                type="button"
                onClick={() => onConfirm?.({ date: dateVal, note: noteVal.trim() })}
                disabled={loading || !/^\d{4}-\d{2}-\d{2}$/.test(dateVal)}
                className="px-4 h-8 rounded-lg bg-emerald-600 text-white text-xs font-semibold hover:bg-emerald-700 cursor-pointer disabled:opacity-40"
              >
                {loading ? 'Đang chạy...' : 'Chạy Sync (Dry Run)'}
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  );
}
