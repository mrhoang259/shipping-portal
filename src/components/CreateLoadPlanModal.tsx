'use client';

import React, { useMemo, useState } from 'react';
import { X, Play, Download, Plus, AlertTriangle, CheckCircle2, Loader2 } from 'lucide-react';
import { supabase } from '@/lib/supabase';
import {
  generateLoadPlanFromOrders,
  type GeneratedLoadPlanRow,
  type LoadPlanGenerationResult,
  type SourceOrderRow,
} from '@/lib/loadPlanGenerator';

interface CreateLoadPlanModalProps {
  open: boolean;
  onClose: () => void;
  existingFactoryPOs: string[];
  onExportExcel: (rows: GeneratedLoadPlanRow[]) => void;
  onApply?: (rows: GeneratedLoadPlanRow[]) => void;
  isVi?: boolean;
}

const toIsoDate = (val: unknown): string => {
  if (!val) return '';
  const d = new Date(String(val));
  if (Number.isNaN(d.getTime())) return '';
  return d.toISOString().slice(0, 10);
};

export default function CreateLoadPlanModal({
  open,
  onClose,
  existingFactoryPOs,
  onExportExcel,
  onApply,
  isVi = true,
}: CreateLoadPlanModalProps) {
  const today = new Date();
  const next30 = new Date(today.getTime() + 30 * 24 * 60 * 60 * 1000);

  const [invoiceMap, setInvoiceMap] = useState<Record<number, string>>({});
  const getRowsWithInvoices = (): GeneratedLoadPlanRow[] => {
    if (!result) return [];
    return result.rows.map((r, i) => ({
      ...r,
      invoice_number: invoiceMap[i] !== undefined ? invoiceMap[i].trim() : (r.invoice_number ?? ''),
    }));
  };
  const handleInvoiceChange = (rowIdx: number, val: string) => {
    if (!result) return;
    const row = result.rows[rowIdx];
    setInvoiceMap((prev) => {
      const next = { ...prev, [rowIdx]: val };
      if (row && row.kind === 'total') {
        for (let i = rowIdx - 1; i >= 0; i--) {
          if (result.rows[i].kind === 'total') break;
          next[i] = val;
        }
      }
      return next;
    });
  };

  const findDuplicateBlockInvoices = (rowsToCheck: GeneratedLoadPlanRow[]): string[] => {
    const invoiceToBlocks = new Map<string, Set<number>>();
    let blockIdx = 0;
    for (let i = 0; i < rowsToCheck.length; i++) {
      const r = rowsToCheck[i];
      if (r.kind !== 'total') {
        const inv = String(r.invoice_number ?? '').trim().toUpperCase();
        if (inv) {
          if (!invoiceToBlocks.has(inv)) invoiceToBlocks.set(inv, new Set());
          invoiceToBlocks.get(inv)!.add(blockIdx);
        }
      } else {
        blockIdx += 1;
      }
    }
    const dups: string[] = [];
    for (const [inv, blocks] of invoiceToBlocks.entries()) {
      if (blocks.size > 1) dups.push(inv);
    }
    return dups;
  };
  const [fromDate, setFromDate] = useState(today.toISOString().slice(0, 10));
  const [toDate, setToDate] = useState(next30.toISOString().slice(0, 10));
  const [selectedOrderTypes, setSelectedOrderTypes] = useState<string[]>(['ON', 'DIST']);

  const toggleOrderType = (type: string) => {
    setSelectedOrderTypes((prev) =>
      prev.includes(type) ? prev.filter((t) => t !== type) : [...prev, type]
    );
  };
  const [loading, setLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState('');
  const [result, setResult] = useState<LoadPlanGenerationResult | null>(null);
  const duplicateInvoices = result ? findDuplicateBlockInvoices(getRowsWithInvoices()) : [];
  const [startInvoice, setStartInvoice] = useState('');
  const handleFillInvoices = () => {
    if (!result) return;
    const raw = startInvoice.trim();
    if (!raw) {
      alert(isVi ? 'Vui lòng nhập số Invoice đầu tiên.' : 'Please enter the starting Invoice number.');
      return;
    }
    const match = raw.match(/^(.*?)(\d+)$/);
    if (!match) {
      alert(
        isVi
          ? 'Số Invoice phải kết thúc bằng chữ số (ví dụ: ON-WSV260046).'
          : 'Invoice number must end with digits (e.g., ON-WSV260046).'
      );
      return;
    }
    const prefix = match[1];
    const numStr = match[2];
    const padLen = numStr.length;
    let currentNum = parseInt(numStr, 10);

    const nextMap: Record<number, string> = {};
    let blockHasData = false;
    for (let i = 0; i < result.rows.length; i++) {
      const row = result.rows[i];
      const invVal = prefix + String(currentNum).padStart(padLen, '0');
      nextMap[i] = invVal;
      if (row.kind !== 'total') {
        blockHasData = true;
      } else {
        if (blockHasData) {
          currentNum += 1;
          blockHasData = false;
        }
      }
    }
    setInvoiceMap(nextMap);
  };
  const [matchedCount, setMatchedCount] = useState<number>(0);

  const hasWarnings = useMemo(() => {
    if (!result) return false;
    return (
      result.duplicatePOs.length > 0 ||
      result.checkCount > 0 ||
      result.manualSplitCount > 0
    );
  }, [result]);

  if (!open) return null;

  const handleGeneratePreview = async () => {
    setLoading(true);
    setErrorMsg('');
    setResult(null);
    setMatchedCount(0);

    try {
      const { data, error } = await supabase
        .from('shipping_summary')
        .select('*');

      if (error) {
        throw new Error(error.message);
      }

      const rawRows = (data ?? []) as SourceOrderRow[];

      const filtered = rawRows.filter((r) => {
        const status = String(r.old_swed ?? r.shipment_status ?? '').trim().toLowerCase();
        if (status === 'shipped' || status === 'cancelled') return false;

        const swedIso = toIsoDate(r.swed ?? r.ship_window_end_date);
        if (!swedIso) return false;
        if (fromDate && swedIso < fromDate) return false;
        if (toDate && swedIso > toDate) return false;
        if (selectedOrderTypes.length > 0) {
          const ot = String(r.order_type ?? '').trim().toUpperCase();
          const matched = selectedOrderTypes.some((t) =>
            t === 'ASP' ? ot.startsWith('ASP') : ot === t
          );
          if (!matched) return false;
        }
        return true;
      });

      setMatchedCount(filtered.length);

      if (filtered.length === 0) {
        setErrorMsg(
          isVi
            ? 'Không tìm thấy đơn chờ xuất nào trong khoảng Ship Window End Date đã chọn.'
            : 'No pending orders found in the selected Ship Window End Date range.'
        );
        return;
      }

      const generated = generateLoadPlanFromOrders(filtered, existingFactoryPOs);
      setResult(generated);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Unexpected error');
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4">
      <div className="flex max-h-[92vh] w-full max-w-6xl flex-col overflow-hidden rounded-xl bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5">
          <div>
            <h2 className="text-lg font-bold text-slate-900">
              {isVi ? 'Tạo Load Plan (Đơn sắp tới hạn)' : 'Create Load Plan (Upcoming Orders)'}
            </h2>
            <p className="text-xs text-slate-500">
              {isVi
                ? 'Nguồn: Đơn chờ xuất (shipping_summary) · Áp dụng quy tắc gom cont modCreateLoadPlan v2.12'
                : 'Source: Pending Orders (shipping_summary) · Uses modCreateLoadPlan v2.12 rules'}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-800"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {/* Filter bar */}
        <div className="flex flex-wrap items-end gap-3 border-b border-slate-200 bg-slate-50 px-5 py-3">
          <div>
            <label className="mb-1 block text-xs font-medium text-slate-600">
              {isVi ? 'SWED từ ngày' : 'SWED From'}
            </label>
            <input
              type="date"
              value={fromDate}
              onChange={(e) => setFromDate(e.target.value)}
              className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-800 focus:border-blue-500 focus:outline-none"
            />
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-slate-600">
              {isVi ? 'SWED đến ngày' : 'SWED To'}
            </label>
            <input
              type="date"
              value={toDate}
              onChange={(e) => setToDate(e.target.value)}
              className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-800 focus:border-blue-500 focus:outline-none"
            />
          </div>
                    <div>
            <label className="mb-1 block text-xs font-medium text-slate-600">
              {isVi ? 'Order Type' : 'Order Type'}
            </label>
            <div className="flex items-center gap-3 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-800">
              {(['ON', 'DIST', 'ASP'] as const).map((type) => (
                <label
                  key={type}
                  className="inline-flex cursor-pointer items-center gap-1.5 select-none"
                >
                  <input
                    type="checkbox"
                    checked={selectedOrderTypes.includes(type)}
                    onChange={() => toggleOrderType(type)}
                    className="h-4 w-4 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                  />
                  <span className="font-medium">{type}</span>
                </label>
              ))}
            </div>
          </div>
          <button
            type="button"
            onClick={handleGeneratePreview}
            disabled={loading}
            className="inline-flex items-center gap-2 rounded-lg bg-blue-600 px-4 py-1.5 text-sm font-medium text-white hover:bg-blue-700 disabled:opacity-60"
          >
            {loading ? <Loader2 className="h-4 w-4 animate-spin" /> : <Play className="h-4 w-4" />}
            {isVi ? 'Tạo bản xem trước' : 'Generate Preview'}
          </button>

          {result && (
            <div className="ml-auto flex flex-wrap items-center gap-3 text-xs font-medium">
              <span className="rounded-full bg-slate-200 px-2.5 py-1 text-slate-700">
                {matchedCount} {isVi ? 'dòng PO' : 'PO rows'}
              </span>
              <span className="rounded-full bg-blue-100 px-2.5 py-1 text-blue-700">
                {result.groupsProcessed} {isVi ? 'nhóm' : 'groups'}
              </span>
              <span className="rounded-full bg-emerald-100 px-2.5 py-1 text-emerald-700">
                {result.containerCount} {isVi ? 'block' : 'blocks'}
              </span>
              {result.checkCount > 0 && (
                <span className="rounded-full bg-red-100 px-2.5 py-1 text-red-700">
                  CHECK: {result.checkCount}
                </span>
              )}
              {result.manualSplitCount > 0 && (
                <span className="rounded-full bg-amber-100 px-2.5 py-1 text-amber-800">
                  Manual Split: {result.manualSplitCount}
                </span>
              )}
            </div>
          )}
        </div>

        {/* Body */}
        <div className="flex-1 overflow-auto p-5">
          {errorMsg && (
            <div className="mb-4 flex items-center gap-2 rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-700">
              <AlertTriangle className="h-4 w-4 shrink-0" />
              {errorMsg}
            </div>
          )}

          {result && (
            <div className="space-y-4">
              {/* Warnings */}
              {hasWarnings ? (
                <div className="space-y-2 rounded-lg border border-amber-200 bg-amber-50 p-3.5 text-xs text-amber-900">
                  <div className="flex items-center gap-1.5 font-semibold">
                    <AlertTriangle className="h-4 w-4 text-amber-600" />
                    {isVi ? 'Cảnh báo cần kiểm tra trước khi xuất:' : 'Warnings to review:'}
                  </div>
                  {result.duplicatePOs.length > 0 && (
                    <div>
                      <b>
                        {isVi
                          ? `PO trùng với Load Plan hiện tại (${result.duplicatePOs.length}): `
                          : `Duplicate POs already in Load Plan (${result.duplicatePOs.length}): `}
                      </b>
                      <span className="font-mono">{result.duplicatePOs.join(', ')}</span>
                    </div>
                  )}
                  {result.checkCount > 0 && (
                    <div>
                      •{' '}
                      {isVi
                        ? `Có ${result.checkCount} PO vượt ngưỡng CBM (AIR > 20 / Ocean > 64 / DIST > 25) đã gắn cờ CHECK.`
                        : `${result.checkCount} oversize PO(s) flagged as CHECK.`}
                    </div>
                  )}
                  {result.manualSplitCount > 0 && (
                    <div>
                      •{' '}
                      {isVi
                        ? `Có ${result.manualSplitCount} nhóm LCL tổng > 64 CBM cần cân nhắc tách thủ công (xem cột Factory Remark).`
                        : `${result.manualSplitCount} LCL group(s) exceed 64 CBM — manual split suggested (see Factory Remark).`}
                    </div>
                  )}
                </div>
              ) : (
                <div className="flex items-center gap-2 rounded-lg border border-emerald-200 bg-emerald-50 px-3.5 py-2.5 text-xs text-emerald-800">
                  <CheckCircle2 className="h-4 w-4 text-emerald-600" />
                  {isVi
                    ? 'Không phát hiện PO trùng hay cảnh báo CHECK / Manual split.'
                    : 'No duplicate POs, CHECK flags, or manual split warnings detected.'}
                </div>
              )}

              {/* Preview Table */}
              <div className="overflow-x-auto rounded-lg border border-slate-200">
                {result && result.rows.length > 0 && (
              <div className="mb-2 flex flex-wrap items-center gap-2 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs">
                <span className="font-medium text-slate-700">
                  {isVi ? 'Điền Invoice tự động từ:' : 'Auto-fill Invoice from:'}
                </span>
                <input
                  type="text"
                  value={startInvoice}
                  onChange={(e) => setStartInvoice(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') handleFillInvoices();
                  }}
                  placeholder="ON-WSV260046"
                  className="w-36 rounded border border-slate-300 bg-white px-2 py-1 text-xs text-slate-900 focus:border-blue-500 focus:outline-none"
                />
                <button
                  type="button"
                  onClick={handleFillInvoices}
                  className="rounded-md bg-blue-600 px-3 py-1 text-xs font-medium text-white hover:bg-blue-700 cursor-pointer"
                >
                  Fill Invoice
                </button>
              </div>
            )}
            {duplicateInvoices.length > 0 && (
              <div className="mb-2 rounded-lg border border-rose-300 bg-rose-50 px-3 py-2 text-xs text-rose-800">
                <span className="font-semibold">
                  {isVi ? '⚠️ Cảnh báo trùng Invoice giữa các block:' : '⚠️ Duplicate Invoice across blocks:'}
                </span>{' '}
                {duplicateInvoices.join(', ')}
              </div>
            )}
            <table className="w-full border-collapse text-left text-xs">
                  <thead className="sticky top-0 bg-slate-100 text-slate-700">
                    <tr>
                      <th className="border-b border-slate-200 px-2.5 py-2 font-semibold">Invoice No</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 font-semibold">Equip Type</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 font-semibold">Factory PO</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 font-semibold">Item</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 font-semibold">Country</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 font-semibold">WH</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 font-semibold">Method</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 font-semibold">Type</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 text-right font-semibold">Qty</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 text-right font-semibold">CTNS</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 text-right font-semibold">CBM</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 font-semibold">SWED</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 text-right font-semibold">Total FOB</th>
                      <th className="border-b border-slate-200 px-2.5 py-2 font-semibold">Factory Remark</th>
                    </tr>
                  </thead>
                  <tbody>
                    {result.rows.map((row, idx) => {
                      const isTotal = row.kind === 'total';
                      const rowClass = isTotal
                        ? row.is_manual_split_warning
                          ? 'bg-sky-100 text-amber-800 italic'
                          : 'bg-sky-50 text-slate-900 italic font-medium'
                        : row.is_check
                        ? 'bg-red-50 text-red-700'
                        : 'hover:bg-slate-50 text-slate-800';

                      return (
                        <tr key={idx} className={`border-b border-slate-100 ${rowClass}`}>
                          <td className="border-b border-slate-100 px-2 py-1">
                        <input
                          type="text"
                          value={invoiceMap[idx] ?? (row.invoice_number ?? '')}
                          onChange={(e) => handleInvoiceChange(idx, e.target.value)}
                          placeholder={isTotal ? 'Gán cả block...' : 'Invoice...'}
                          className="w-28 rounded border border-slate-300 px-1.5 py-0.5 text-xs text-slate-900 focus:border-blue-500 focus:outline-none"
                        />
                      </td>
                      <td className="whitespace-nowrap px-2.5 py-1.5 font-medium">{row.equip_type}</td>
                          <td className="whitespace-nowrap px-2.5 py-1.5">{row.factory_po_number}</td>
                          <td className="whitespace-nowrap px-2.5 py-1.5">{row.buyer_item_number}</td>
                          <td className="whitespace-nowrap px-2.5 py-1.5">{row.destination_country}</td>
                          <td className="whitespace-nowrap px-2.5 py-1.5">{row.warehouse_code}</td>
                          <td className="whitespace-nowrap px-2.5 py-1.5">{row.shipment_method}</td>
                          <td className="whitespace-nowrap px-2.5 py-1.5">{row.order_type}</td>
                          <td className="whitespace-nowrap px-2.5 py-1.5 text-right">
                            {row.quantity_prs.toLocaleString()}
                          </td>
                          <td className="whitespace-nowrap px-2.5 py-1.5 text-right">
                            {row.ctns.toLocaleString()}
                          </td>
                          <td className="whitespace-nowrap px-2.5 py-1.5 text-right">
                            {row.cbm.toFixed(3)}
                          </td>
                          <td className="whitespace-nowrap px-2.5 py-1.5">{row.swed}</td>
                          <td className="whitespace-nowrap px-2.5 py-1.5 text-right">
                            ${row.total_fob_amount.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="max-w-xs truncate px-2.5 py-1.5" title={row.factory_remark}>
                            {row.factory_remark}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {!result && !errorMsg && !loading && (
            <div className="flex h-48 items-center justify-center text-sm text-slate-400">
              {isVi
                ? 'Chọn khoảng Ship Window End Date (SWED) và bấm "Tạo bản xem trước".'
                : 'Select a Ship Window End Date (SWED) range and click "Generate Preview".'}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-between border-t border-slate-200 bg-slate-50 px-5 py-3">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg border border-slate-300 bg-white px-4 py-1.5 text-sm font-medium text-slate-700 hover:bg-slate-100"
          >
            {isVi ? 'Đóng' : 'Close'}
          </button>
          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={!result || result.rows.length === 0}
              onClick={() => {
                if (!result) return;
                const rowsOut = getRowsWithInvoices();
                const dups = findDuplicateBlockInvoices(rowsOut);
                if (dups.length > 0) {
                  alert(
                    isVi
                      ? `Cảnh báo: Số Invoice bị trùng ở nhiều block khác nhau:\n- ${dups.join('\n- ')}\n\nVui lòng kiểm tra và sửa lại trước khi xuất Excel.`
                      : `Warning: Duplicate Invoice numbers across different blocks:\n- ${dups.join('\n- ')}\n\nPlease fix them before exporting to Excel.`
                  );
                  return;
                }
                onExportExcel(rowsOut);
              }}
              className="inline-flex items-center gap-2 rounded-lg bg-emerald-600 px-4 py-1.5 text-sm font-medium text-white hover:bg-emerald-700 disabled:opacity-50"
            >
              <Download className="h-4 w-4" />
              {isVi ? 'Xuất Excel (Template)' : 'Export Excel (Template)'}
            </button>
            {onApply && (
              <button
                type="button"
                disabled={!result || result.rows.length === 0}
                onClick={() => {
                  if (!result) return;
                  const rowsOut = getRowsWithInvoices();
                  const dups = findDuplicateBlockInvoices(rowsOut);
                  if (dups.length > 0) {
                    alert(
                      isVi
                        ? `Cảnh báo: Số Invoice bị trùng ở nhiều block khác nhau:\n- ${dups.join('\n- ')}\n\nVui lòng kiểm tra và sửa lại trước khi lưu vào Load Plan.`
                        : `Warning: Duplicate Invoice numbers across different blocks:\n- ${dups.join('\n- ')}\n\nPlease fix them before saving to Load Plan.`
                    );
                    return;
                  }
                  onApply(rowsOut);
                  onClose();
                }}
                className="inline-flex items-center gap-2 rounded-lg bg-blue-600 px-4 py-1.5 text-sm font-medium text-white hover:bg-blue-700 disabled:opacity-50"
              >
                <Plus className="h-4 w-4" />
                {isVi ? 'Lưu vào Load Plan' : 'Append to Load Plan'}
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}