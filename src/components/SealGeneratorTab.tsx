'use client';

import React, { useEffect, useMemo, useRef, useState } from 'react';
import { supabase } from '@/lib/supabase';
import * as XLSX from 'xlsx';
import QRCode from 'qrcode';
import JsBarcode from 'jsbarcode';
import {
  Plus,
  Download,
  ShoppingCart,
  ArrowRightLeft,
  RefreshCw,
  X,
  QrCode,
  ScanBarcode,
} from 'lucide-react';

interface SealOrderRow {
  id: string;
  seal_number: string;
  seal_type: string;
  status: 'draft' | 'ordered' | 'stocked';
  orders_date: string | null;
  received_date: string | null;
  remark: string | null;
  created_at: string;
}

const CHARS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789';

function generateRandomCode(): string {
  let suffix = '';
  for (let i = 0; i < 5; i++) {
    suffix += CHARS.charAt(Math.floor(Math.random() * CHARS.length));
  }
  return `WSV-${suffix}`;
}

function QrCell({ value }: { value: string }) {
  const [dataUrl, setDataUrl] = useState<string>('');
  useEffect(() => {
    let active = true;
    QRCode.toDataURL(value, { width: 56, margin: 1 })
      .then((url) => {
        if (active) setDataUrl(url);
      })
      .catch(() => {});
    return () => {
      active = false;
    };
  }, [value]);

  if (!dataUrl) return <div className="w-10 h-10 bg-slate-100 rounded animate-pulse" />;
  return <img src={dataUrl} alt={value} className="w-10 h-10 border border-slate-200 rounded bg-white" />;
}

function BarcodeCell({ value }: { value: string }) {
  const svgRef = useRef<SVGSVGElement | null>(null);
  useEffect(() => {
    if (svgRef.current) {
      try {
        JsBarcode(svgRef.current, value, {
          format: 'CODE128',
          width: 1.1,
          height: 28,
          displayValue: false,
          margin: 2,
        });
      } catch {
        // ignore invalid barcode render
      }
    }
  }, [value]);

  return <svg ref={svgRef} className="h-9 bg-white border border-slate-200 rounded px-1" />;
}

export default function SealGeneratorTab({
  onStockTransferred,
}: {
  onStockTransferred?: () => void;
}) {
  const [rows, setRows] = useState<SealOrderRow[]>([]);
  const [loading, setLoading] = useState(false);
  const [generating, setGenerating] = useState(false);
  const [processing, setProcessing] = useState(false);
  const [toast, setToast] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  const [qty, setQty] = useState<number>(10);
  const [sealType, setSealType] = useState<string>('Bolt seal');
  const [codeMode, setCodeMode] = useState<'qr' | 'barcode'>('qr');
  const [receivedDate, setReceivedDate] = useState<string>(
    new Date().toISOString().slice(0, 10)
  );
  const [statusFilter, setStatusFilter] = useState<'ALL' | 'draft' | 'ordered' | 'stocked'>('ALL');

  const [showOrderModal, setShowOrderModal] = useState(false);
  const [showStockModal, setShowStockModal] = useState(false);
  const [orderRemark, setOrderRemark] = useState('');

  const loadOrders = async () => {
    setLoading(true);
    const { data, error } = await supabase
      .from('seal_orders')
      .select('*')
      .order('created_at', { ascending: false });
    if (error) {
      setToast({ type: 'err', text: `Lỗi tải danh sách tạo seal: ${error.message}` });
    } else {
      setRows((data as SealOrderRow[]) || []);
    }
    setLoading(false);
  };

  useEffect(() => {
    loadOrders();
  }, []);

  const filtered = useMemo(() => {
    return rows.filter((r) => statusFilter === 'ALL' || r.status === statusFilter);
  }, [rows, statusFilter]);

  const draftRows = useMemo(() => rows.filter((r) => r.status === 'draft'), [rows]);
  const orderedRows = useMemo(() => rows.filter((r) => r.status === 'ordered'), [rows]);

  const handleGenerate = async () => {
    const count = Math.max(1, Math.min(500, Math.floor(Number(qty) || 0)));
    if (count <= 0) {
      setToast({ type: 'err', text: 'Số lượng cần tạo phải lớn hơn 0.' });
      return;
    }

    setGenerating(true);
    setToast(null);
    try {
      // Lay toan bo ma seal da co (In Stock, Used, Transferred) va ma dang cho don mua
      const [{ data: existingSeals }, { data: existingOrders }] = await Promise.all([
        supabase.from('seals').select('seal_number'),
        supabase.from('seal_orders').select('seal_number'),
      ]);

      const usedSet = new Set<string>();
      (existingSeals || []).forEach((r: any) =>
        usedSet.add(String(r.seal_number || '').trim().toUpperCase())
      );
      (existingOrders || []).forEach((r: any) =>
        usedSet.add(String(r.seal_number || '').trim().toUpperCase())
      );

      const newCodes: string[] = [];
      let guard = 0;
      while (newCodes.length < count && guard < count * 50) {
        guard += 1;
        const candidate = generateRandomCode().toUpperCase();
        if (!usedSet.has(candidate)) {
          usedSet.add(candidate);
          newCodes.push(candidate);
        }
      }

      if (newCodes.length < count) {
        setToast({ type: 'err', text: 'Không đủ mã không trùng, vui lòng thử lại.' });
        return;
      }

      const payload = newCodes.map((code) => ({
        seal_number: code,
        seal_type: sealType,
        status: 'draft',
        orders_date: null,
        received_date: null,
        remark: null,
      }));

      const { error } = await supabase.from('seal_orders').insert(payload);
      if (error) {
        setToast({ type: 'err', text: `Lỗi lưu mã seal mới: ${error.message}` });
      } else {
        setToast({
          type: 'ok',
          text: `Đã tạo ${newCodes.length} mã seal mới (${sealType}) không trùng lặp.`,
        });
        await loadOrders();
      }
    } catch (err: any) {
      setToast({ type: 'err', text: `Lỗi generate seal: ${err?.message || err}` });
    } finally {
      setGenerating(false);
    }
  };

  const handleExportExcel = () => {
    if (filtered.length === 0) {
      setToast({ type: 'err', text: 'Không có dữ liệu để xuất Excel.' });
      return;
    }
    const exportRows = filtered.map((r, idx) => ({
      STT: idx + 1,
      'Seal Number': r.seal_number,
      'Seal type': r.seal_type,
      'Trạng thái':
        r.status === 'draft'
          ? 'Mới tạo'
          : r.status === 'ordered'
          ? 'Đã gửi đơn mua'
          : 'Đã chuyển Stock',
      'Orders date': r.orders_date || '',
      'Received date': r.received_date || '',
      Remark: r.remark || '',
    }));
    const ws = XLSX.utils.json_to_sheet(exportRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Generated_Seals');
    const today = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `Generated_Seals_${today}.xlsx`);
    setToast({ type: 'ok', text: `Đã xuất ${exportRows.length} mã seal ra file Excel.` });
  };

  const handleConfirmOrder = async () => {
    if (draftRows.length === 0) return;
    setProcessing(true);
    setToast(null);
    const today = new Date().toISOString().slice(0, 10);
    const ids = draftRows.map((r) => r.id);
    const { error } = await supabase
      .from('seal_orders')
      .update({
        status: 'ordered',
        orders_date: today,
        remark: orderRemark.trim() || 'Đã gửi đơn mua hàng',
        updated_at: new Date().toISOString(),
      })
      .in('id', ids);

    if (error) {
      setToast({ type: 'err', text: `Lỗi chuyển đơn mua: ${error.message}` });
    } else {
      setShowOrderModal(false);
      setOrderRemark('');
      setToast({
        type: 'ok',
        text: `Đã đánh dấu "Đã gửi đơn mua" cho ${ids.length} mã seal.`,
      });
      await loadOrders();
    }
    setProcessing(false);
  };

  const handleConfirmTransferStock = async () => {
    if (orderedRows.length === 0) return;
    if (!receivedDate) {
      setToast({ type: 'err', text: 'Vui lòng nhập ngày nhận seal trước khi chuyển Stock.' });
      return;
    }

    setProcessing(true);
    setToast(null);
    const today = new Date().toISOString().slice(0, 10);

    // Chuyen danh sach so seal (KHONG bao gom ma vach/QR) sang bang seals
    const sealPayload = orderedRows.map((r) => ({
      seal_number: r.seal_number.toUpperCase(),
      orders_date: r.orders_date || today,
      received_date: receivedDate,
      status: 'In Stock',
      seal_type: r.seal_type || 'Bolt seal',
      remark: r.remark || null,
      source_module: 'generator',
      updated_at: new Date().toISOString(),
    }));

    const { error: insertErr } = await supabase
      .from('seals')
      .upsert(sealPayload, { onConflict: 'seal_number' });

    if (insertErr) {
      setToast({ type: 'err', text: `Lỗi chuyển sang bảng seals: ${insertErr.message}` });
      setProcessing(false);
      return;
    }

    const { error: updateErr } = await supabase
      .from('seal_orders')
      .update({
        status: 'stocked',
        received_date: receivedDate,
        updated_at: new Date().toISOString(),
      })
      .in(
        'id',
        orderedRows.map((r) => r.id)
      );

    if (updateErr) {
      setToast({ type: 'err', text: `Lỗi cập nhật trạng thái đơn mua: ${updateErr.message}` });
    } else {
      setShowStockModal(false);
      setToast({
        type: 'ok',
        text: `Đã chuyển ${orderedRows.length} mã seal sang Stock (trang Theo dõi Seal).`,
      });
      await loadOrders();
      onStockTransferred?.();
    }
    setProcessing(false);
  };

  return (
    <div className="space-y-4">
      {toast && (
        <div
          className={`px-4 py-2.5 rounded-lg text-xs font-medium border ${
            toast.type === 'ok'
              ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
              : 'bg-rose-50 border-rose-200 text-rose-700'
          }`}
        >
          {toast.text}
        </div>
      )}

      {/* Control Panel */}
      <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm space-y-4">
        <div className="flex items-center justify-between flex-wrap gap-2">
          <div className="flex items-center gap-2">
            <h2 className="text-sm font-bold text-slate-900">Tạo số Seal mới (WSV-XXXXX)</h2>
            <span className="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-slate-100 text-slate-600">
              Không trùng lặp
            </span>
          </div>
          <button
            type="button"
            onClick={loadOrders}
            className="px-3 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-xs font-medium inline-flex items-center gap-1.5"
          >
            <RefreshCw className="w-3.5 h-3.5" /> Làm mới
          </button>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end">
          <div className="md:col-span-2">
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">
              Số lượng cần tạo
            </label>
            <input
              type="number"
              min={1}
              max={500}
              value={qty}
              onChange={(e) => setQty(Number(e.target.value))}
              className="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg"
            />
          </div>

          <div className="md:col-span-3">
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">
              Loại Seal
            </label>
            <select
              value={sealType}
              onChange={(e) => setSealType(e.target.value)}
              className="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg bg-white"
            >
              <option value="Bolt seal">Bolt seal</option>
              <option value="Cable seal">Cable seal</option>
            </select>
          </div>

          <div className="md:col-span-4">
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">
              Hiển thị mã
            </label>
            <div className="flex items-center gap-4 py-1.5">
              <label className="inline-flex items-center gap-1.5 text-xs cursor-pointer">
                <input
                  type="radio"
                  name="codeMode"
                  checked={codeMode === 'qr'}
                  onChange={() => setCodeMode('qr')}
                />
                <QrCode className="w-3.5 h-3.5 text-slate-600" /> QR Code
              </label>
              <label className="inline-flex items-center gap-1.5 text-xs cursor-pointer">
                <input
                  type="radio"
                  name="codeMode"
                  checked={codeMode === 'barcode'}
                  onChange={() => setCodeMode('barcode')}
                />
                <ScanBarcode className="w-3.5 h-3.5 text-slate-600" /> Mã vạch (Barcode)
              </label>
            </div>
          </div>

          <div className="md:col-span-3">
            <button
              type="button"
              disabled={generating}
              onClick={handleGenerate}
              className="w-full px-4 py-2 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5 disabled:opacity-60"
            >
              <Plus className="w-4 h-4" />
              {generating ? 'Đang tạo...' : 'Generate Seal'}
            </button>
          </div>
        </div>
      </div>

      {/* Action Bar */}
      <div className="bg-white rounded-xl border border-slate-200 p-3.5 shadow-sm flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleExportExcel}
            className="px-3.5 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold inline-flex items-center gap-1.5"
          >
            <Download className="w-3.5 h-3.5" /> Xuất Excel
          </button>

          <button
            type="button"
            disabled={draftRows.length === 0}
            onClick={() => setShowOrderModal(true)}
            className="px-3.5 py-2 rounded-lg bg-amber-500 hover:bg-amber-600 text-white text-xs font-semibold inline-flex items-center gap-1.5 disabled:opacity-50"
          >
            <ShoppingCart className="w-3.5 h-3.5" /> Chuyển đơn mua ({draftRows.length})
          </button>

          <select
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value as any)}
            className="px-3 py-2 text-xs border border-slate-300 rounded-lg bg-white"
          >
            <option value="ALL">Tất cả trạng thái</option>
            <option value="draft">Mới tạo</option>
            <option value="ordered">Đã gửi đơn mua</option>
            <option value="stocked">Đã chuyển Stock</option>
          </select>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <label className="text-xs font-semibold text-slate-600">Ngày nhận seal:</label>
          <input
            type="date"
            value={receivedDate}
            onChange={(e) => setReceivedDate(e.target.value)}
            className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white"
          />
          <button
            type="button"
            disabled={orderedRows.length === 0}
            onClick={() => setShowStockModal(true)}
            className="px-3.5 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 disabled:opacity-50"
          >
            <ArrowRightLeft className="w-3.5 h-3.5" /> Chuyển Stock ({orderedRows.length})
          </button>
        </div>
      </div>

      {/* Table */}
      <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
        <div className="overflow-auto max-h-[60vh]">
          <table className="w-full text-xs text-left">
            <thead className="bg-slate-100 text-slate-700 sticky top-0 z-10 border-b border-slate-200">
              <tr>
                <th className="px-3 py-2.5 font-semibold w-12">STT</th>
                <th className="px-3 py-2.5 font-semibold">Seal Number</th>
                <th className="px-3 py-2.5 font-semibold">Loại Seal</th>
                <th className="px-3 py-2.5 font-semibold">
                  {codeMode === 'qr' ? 'QR Code' : 'Mã vạch (Barcode)'}
                </th>
                <th className="px-3 py-2.5 font-semibold">Trạng thái đơn mua</th>
                <th className="px-3 py-2.5 font-semibold">Ngày đặt</th>
                <th className="px-3 py-2.5 font-semibold">Ngày nhận seal</th>
                <th className="px-3 py-2.5 font-semibold">Ghi chú</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {loading ? (
                <tr>
                  <td colSpan={8} className="px-4 py-8 text-center text-slate-400">
                    Đang tải danh sách...
                  </td>
                </tr>
              ) : filtered.length === 0 ? (
                <tr>
                  <td colSpan={8} className="px-4 py-8 text-center text-slate-400">
                    Chưa có mã seal nào được tạo. Chọn số lượng và bấm "Generate Seal".
                  </td>
                </tr>
              ) : (
                filtered.map((r, idx) => (
                  <tr key={r.id} className="hover:bg-slate-50">
                    <td className="px-3 py-2 text-slate-500">{idx + 1}</td>
                    <td className="px-3 py-2 font-mono font-bold text-slate-900">
                      {r.seal_number}
                    </td>
                    <td className="px-3 py-2 text-slate-700">{r.seal_type}</td>
                    <td className="px-3 py-2">
                      {codeMode === 'qr' ? (
                        <QrCell value={r.seal_number} />
                      ) : (
                        <BarcodeCell value={r.seal_number} />
                      )}
                    </td>
                    <td className="px-3 py-2">
                      <span
                        className={`px-2 py-0.5 rounded-full text-[11px] font-semibold ${
                          r.status === 'draft'
                            ? 'bg-slate-100 text-slate-700'
                            : r.status === 'ordered'
                            ? 'bg-amber-100 text-amber-800'
                            : 'bg-emerald-100 text-emerald-700'
                        }`}
                      >
                        {r.status === 'draft'
                          ? 'Mới tạo'
                          : r.status === 'ordered'
                          ? 'Đã gửi đơn mua'
                          : 'Đã chuyển Stock'}
                      </span>
                    </td>
                    <td className="px-3 py-2 text-slate-600">{r.orders_date || '-'}</td>
                    <td className="px-3 py-2 text-slate-600">{r.received_date || '-'}</td>
                    <td className="px-3 py-2 text-slate-500">{r.remark || '-'}</td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Modal xac nhan Chuyen don mua */}
      {showOrderModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-[1px] flex items-center justify-center p-4">
          <div className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-md overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-bold text-slate-900">
                Xác nhận chuyển đơn mua ({draftRows.length} seal)
              </h3>
              <button
                type="button"
                onClick={() => setShowOrderModal(false)}
                className="text-slate-400 hover:text-slate-700"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-5 space-y-3">
              <p className="text-xs text-slate-600">
                Hệ thống sẽ đánh dấu <strong>{draftRows.length}</strong> mã seal mới tạo sang trạng thái{' '}
                <strong>Đã gửi đơn mua</strong> và ghi nhận ngày đặt hôm nay.
              </p>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Ghi chú đơn mua (tùy chọn)
                </label>
                <input
                  type="text"
                  value={orderRemark}
                  onChange={(e) => setOrderRemark(e.target.value)}
                  placeholder="Vd: Đơn mua đợt 1 tháng 12..."
                  className="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg"
                />
              </div>
            </div>
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowOrderModal(false)}
                className="px-3.5 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-medium text-slate-700"
              >
                Hủy
              </button>
              <button
                type="button"
                disabled={processing}
                onClick={handleConfirmOrder}
                className="px-4 py-1.5 rounded-lg bg-amber-500 hover:bg-amber-600 text-white text-xs font-semibold disabled:opacity-50"
              >
                {processing ? 'Đang xử lý...' : 'Xác nhận đã gửi đơn mua'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal xac nhan Chuyen Stock */}
      {showStockModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-[1px] flex items-center justify-center p-4">
          <div className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-md overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-bold text-slate-900">
                Xác nhận chuyển Stock ({orderedRows.length} seal)
              </h3>
              <button
                type="button"
                onClick={() => setShowStockModal(false)}
                className="text-slate-400 hover:text-slate-700"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-5 space-y-2 text-xs text-slate-600">
              <p>
                Chuyển <strong>{orderedRows.length}</strong> mã seal sang danh sách{' '}
                <strong>Theo dõi Seal (In Stock)</strong> (chỉ chuyển dữ liệu số seal, không bao gồm mã QR/mã vạch).
              </p>
              <p>
                Ngày nhận seal: <strong className="text-slate-900">{receivedDate}</strong>
              </p>
            </div>
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowStockModal(false)}
                className="px-3.5 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-medium text-slate-700"
              >
                Hủy
              </button>
              <button
                type="button"
                disabled={processing}
                onClick={handleConfirmTransferStock}
                className="px-4 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold disabled:opacity-50"
              >
                {processing ? 'Đang chuyển...' : 'Xác nhận chuyển Stock'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}