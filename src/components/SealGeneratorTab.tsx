'use client';

import React, { useEffect, useMemo, useRef, useState } from 'react';
import { supabase } from '@/lib/supabase';
import ExcelJS from 'exceljs';
import { jsPDF } from 'jspdf';
import QRCode from 'qrcode';
import JsBarcode from 'jsbarcode';
import {
  Plus,
  Download,
  FileText,
  Trash2,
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

async function generateCodeDataUrl(value: string, mode: 'qr' | 'barcode'): Promise<string> {
  if (mode === 'qr') {
    return QRCode.toDataURL(value, { width: 220, margin: 1 });
  }
  const canvas = document.createElement('canvas');
  JsBarcode(canvas, value, {
    format: 'CODE128',
    width: 2,
    height: 60,
    displayValue: true,
    fontSize: 14,
    margin: 6,
  });
  return canvas.toDataURL('image/png');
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
  const [exporting, setExporting] = useState<'excel' | 'pdf' | null>(null);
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
  const [showDeleteModal, setShowDeleteModal] = useState(false);
  const [orderRemark, setOrderRemark] = useState('');
  const [selectedIds, setSelectedIds] = useState<string[]>([]);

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

  useEffect(() => {
    if (!toast) return;
    const timer = setTimeout(() => setToast(null), 3000);
    return () => clearTimeout(timer);
  }, [toast]);

  const filtered = useMemo(() => {
    return rows.filter((r) => statusFilter === 'ALL' || r.status === statusFilter);
  }, [rows, statusFilter]);

  const draftRows = useMemo(() => {
    const selectedSet = new Set(selectedIds);
    const allDrafts = rows.filter((r) => r.status === 'draft');
    if (selectedIds.length === 0) return allDrafts;
    return allDrafts.filter((r) => selectedSet.has(r.id));
  }, [rows, selectedIds]);

  const orderedRows = useMemo(() => {
    const selectedSet = new Set(selectedIds);
    const allOrdered = rows.filter((r) => r.status === 'ordered');
    if (selectedIds.length === 0) return allOrdered;
    return allOrdered.filter((r) => selectedSet.has(r.id));
  }, [rows, selectedIds]);

  const deletableRows = useMemo(() => {
    const selectedSet = new Set(selectedIds);
    return rows.filter((r) => selectedSet.has(r.id) && r.status !== 'stocked');
  }, [rows, selectedIds]);

  const getExportTargetRows = () => {
    if (selectedIds.length > 0) {
      const selectedSet = new Set(selectedIds);
      return filtered.filter((r) => selectedSet.has(r.id));
    }
    return filtered;
  };

  const allFilteredSelected =
    filtered.length > 0 && filtered.every((r) => selectedIds.includes(r.id));

  const toggleSelectAllOrders = () => {
    if (allFilteredSelected) {
      const fIds = new Set(filtered.map((r) => r.id));
      setSelectedIds((prev) => prev.filter((id) => !fIds.has(id)));
    } else {
      const merged = new Set([...selectedIds, ...filtered.map((r) => r.id)]);
      setSelectedIds(Array.from(merged));
    }
  };

  const toggleSelectOrder = (id: string) => {
    setSelectedIds((prev) =>
      prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]
    );
  };

  const handleGenerate = async () => {
    const count = Math.max(1, Math.min(500, Math.floor(Number(qty) || 0)));
    if (count <= 0) {
      setToast({ type: 'err', text: 'Số lượng cần tạo phải lớn hơn 0.' });
      return;
    }

    setGenerating(true);
    setToast(null);
    try {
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

  // Xuat Excel kem hinh anh QR / Barcode nhung truc tiep vao tung o
  const handleExportExcel = async () => {
    const targets = getExportTargetRows();
    if (targets.length === 0) {
      setToast({ type: 'err', text: 'Không có dữ liệu để xuất Excel.' });
      return;
    }

    setExporting('excel');
    setToast(null);
    try {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('Generated_Seals');

      sheet.columns = [
        { header: 'STT', key: 'stt', width: 7 },
        { header: 'Seal Number', key: 'seal_number', width: 18 },
        { header: 'Loại Seal', key: 'seal_type', width: 15 },
        { header: codeMode === 'qr' ? 'QR Code' : 'Barcode', key: 'code_img', width: codeMode === 'qr' ? 16 : 28 },
        { header: 'Trạng thái', key: 'status', width: 18 },
        { header: 'Ngày đặt', key: 'orders_date', width: 14 },
        { header: 'Ngày nhận seal', key: 'received_date', width: 14 },
        { header: 'Ghi chú', key: 'remark', width: 24 },
      ];

      sheet.getRow(1).font = { bold: true };
      sheet.getRow(1).alignment = { vertical: 'middle', horizontal: 'center' };
      sheet.getRow(1).height = 24;

      for (let i = 0; i < targets.length; i++) {
        const r = targets[i];
        const rowIndex = i + 2;
        const row = sheet.addRow({
          stt: i + 1,
          seal_number: r.seal_number,
          seal_type: r.seal_type,
          code_img: '',
          status:
            r.status === 'draft'
              ? 'Mới tạo'
              : r.status === 'ordered'
              ? 'Đã gửi đơn mua'
              : 'Đã chuyển Stock',
          orders_date: r.orders_date || '',
          received_date: r.received_date || '',
          remark: r.remark || '',
        });

        row.height = codeMode === 'qr' ? 76 : 52;
        row.alignment = { vertical: 'middle', horizontal: 'center' };
        row.getCell('seal_number').font = { bold: true };

        const dataUrl = await generateCodeDataUrl(r.seal_number, codeMode);
        const base64 = dataUrl.split(',')[1];
        const imageId = workbook.addImage({
          base64,
          extension: 'png',
        });

        sheet.addImage(imageId, {
          tl: { col: 3.12, row: rowIndex - 1 + 0.08 },
          ext: codeMode === 'qr' ? { width: 88, height: 88 } : { width: 180, height: 58 },
        });
      }

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const today = new Date().toISOString().slice(0, 10);
      a.href = url;
      a.download = `Generated_Seals_${codeMode.toUpperCase()}_${today}.xlsx`;
      a.click();
      URL.revokeObjectURL(url);

      setToast({
        type: 'ok',
        text: `Đã xuất ${targets.length} mã seal kèm hình ${codeMode === 'qr' ? 'QR Code' : 'Barcode'} ra Excel.`,
      });
    } catch (err: any) {
      setToast({ type: 'err', text: `Lỗi xuất Excel: ${err?.message || err}` });
    } finally {
      setExporting(null);
    }
  };

  // Xuat PDF tai thang file PDF chua ma QR / Barcode
  const handleExportPdf = async () => {
    const targets = getExportTargetRows();
    if (targets.length === 0) {
      setToast({ type: 'err', text: 'Không có dữ liệu để xuất PDF.' });
      return;
    }

    setExporting('pdf');
    setToast(null);
    try {
      const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
      const pageW = doc.internal.pageSize.getWidth();
      const pageH = doc.internal.pageSize.getHeight();
      const marginX = 12;
      const startY = 22;

      const drawHeader = (pageNum: number) => {
        doc.setFontSize(13);
        doc.setFont('helvetica', 'bold');
        doc.text(
          `SEAL ${codeMode === 'qr' ? 'QR CODE' : 'BARCODE'} LIST (${targets.length})`,
          marginX,
          12
        );
        doc.setFontSize(8);
        doc.setFont('helvetica', 'normal');
        doc.text(
          `Date: ${new Date().toISOString().slice(0, 10)}  |  Page ${pageNum}`,
          pageW - marginX,
          12,
          { align: 'right' }
        );
      };

      const cols = codeMode === 'qr' ? 4 : 3;
      const gap = 4;
      const cardW = (pageW - marginX * 2 - gap * (cols - 1)) / cols;
      const cardH = codeMode === 'qr' ? 50 : 34;

      let pageNum = 1;
      drawHeader(pageNum);
      let x = marginX;
      let y = startY;

      for (let i = 0; i < targets.length; i++) {
        if (y + cardH > pageH - 12) {
          doc.addPage();
          pageNum += 1;
          drawHeader(pageNum);
          x = marginX;
          y = startY;
        }

        const r = targets[i];
        doc.setDrawColor(203, 213, 225);
        doc.roundedRect(x, y, cardW, cardH, 2, 2);

        const dataUrl = await generateCodeDataUrl(r.seal_number, codeMode);
        if (codeMode === 'qr') {
          const imgSize = 30;
          doc.addImage(dataUrl, 'PNG', x + (cardW - imgSize) / 2, y + 3, imgSize, imgSize);
          doc.setFontSize(9);
          doc.setFont('helvetica', 'bold');
          doc.text(r.seal_number, x + cardW / 2, y + 39, { align: 'center' });
          doc.setFontSize(7);
          doc.setFont('helvetica', 'normal');
          doc.text(r.seal_type || '', x + cardW / 2, y + 44, { align: 'center' });
        } else {
          doc.addImage(dataUrl, 'PNG', x + 3, y + 4, cardW - 6, 19);
          doc.setFontSize(8.5);
          doc.setFont('helvetica', 'bold');
          doc.text(r.seal_number, x + cardW / 2, y + 27, { align: 'center' });
          doc.setFontSize(7);
          doc.setFont('helvetica', 'normal');
          doc.text(r.seal_type || '', x + cardW / 2, y + 31, { align: 'center' });
        }

        if ((i + 1) % cols === 0) {
          x = marginX;
          y += cardH + gap;
        } else {
          x += cardW + gap;
        }
      }

      const today = new Date().toISOString().slice(0, 10);
      doc.save(`Seal_${codeMode.toUpperCase()}_${today}.pdf`);
      setToast({
        type: 'ok',
        text: `Đã tải file Seal_${codeMode.toUpperCase()}_${today}.pdf (${targets.length} mã).`,
      });
    } catch (err: any) {
      setToast({ type: 'err', text: `Lỗi xuất PDF: ${err?.message || err}` });
    } finally {
      setExporting(null);
    }
  };

  const handleConfirmDelete = async () => {
    if (deletableRows.length === 0) return;
    setProcessing(true);
    setToast(null);
    const ids = deletableRows.map((r) => r.id);
    const { error } = await supabase.from('seal_orders').delete().in('id', ids);

    if (error) {
      setToast({ type: 'err', text: `Lỗi xóa số seal: ${error.message}` });
    } else {
      setShowDeleteModal(false);
      setSelectedIds([]);
      setToast({ type: 'ok', text: `Đã xóa ${ids.length} mã seal.` });
      await loadOrders();
    }
    setProcessing(false);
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
      setSelectedIds([]);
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
      setSelectedIds([]);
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
            disabled={exporting !== null}
            onClick={handleExportExcel}
            className="px-3.5 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 disabled:opacity-50"
          >
            <Download className="w-3.5 h-3.5" />
            {exporting === 'excel' ? 'Đang xuất...' : 'Xuất Excel'}
          </button>

          <button
            type="button"
            disabled={exporting !== null}
            onClick={handleExportPdf}
            className="px-3.5 py-2 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 disabled:opacity-50"
          >
            <FileText className="w-3.5 h-3.5" />
            {exporting === 'pdf' ? 'Đang tạo PDF...' : 'Xuất PDF'}
          </button>

          <button
            type="button"
            disabled={deletableRows.length === 0}
            onClick={() => setShowDeleteModal(true)}
            className="px-3.5 py-2 rounded-lg bg-slate-700 hover:bg-slate-800 text-white text-xs font-semibold inline-flex items-center gap-1.5 disabled:opacity-50"
            title="Chọn các dòng Mới tạo hoặc Đã gửi đơn mua để xóa"
          >
            <Trash2 className="w-3.5 h-3.5" /> Xóa ({deletableRows.length})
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
                <th className="px-3 py-2.5 font-semibold w-10 text-center">
                  <input
                    type="checkbox"
                    checked={allFilteredSelected}
                    onChange={toggleSelectAllOrders}
                    className="rounded border-slate-300 cursor-pointer"
                    title="Chọn tất cả"
                  />
                </th>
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
                  <td colSpan={9} className="px-4 py-8 text-center text-slate-400">
                    Đang tải danh sách...
                  </td>
                </tr>
              ) : filtered.length === 0 ? (
                <tr>
                  <td colSpan={9} className="px-4 py-8 text-center text-slate-400">
                    Chưa có mã seal nào được tạo. Chọn số lượng và bấm "Generate Seal".
                  </td>
                </tr>
              ) : (
                filtered.map((r, idx) => (
                  <tr key={r.id} className="hover:bg-slate-50">
                    <td className="px-3 py-2 text-center">
                      <input
                        type="checkbox"
                        checked={selectedIds.includes(r.id)}
                        onChange={() => toggleSelectOrder(r.id)}
                        className="rounded border-slate-300 cursor-pointer"
                      />
                    </td>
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

      {/* Modal xac nhan Xoa */}
      {showDeleteModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-[1px] flex items-center justify-center p-4">
          <div className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-md overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-bold text-slate-900">
                Xác nhận xóa ({deletableRows.length} seal)
              </h3>
              <button
                type="button"
                onClick={() => setShowDeleteModal(false)}
                className="text-slate-400 hover:text-slate-700"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-5 space-y-2 text-xs text-slate-600">
              <p>
                Anh có chắc chắn muốn xóa <strong>{deletableRows.length}</strong> mã seal đã chọn khỏi danh sách tạo seal không?
              </p>
              <p className="text-[11px] text-amber-700">
                Lưu ý: Hệ thống chỉ xóa các dòng <strong>Mới tạo</strong> hoặc <strong>Đã gửi đơn mua</strong> (không xóa dòng Đã chuyển Stock).
              </p>
            </div>
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowDeleteModal(false)}
                className="px-3.5 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-medium text-slate-700"
              >
                Hủy
              </button>
              <button
                type="button"
                disabled={processing}
                onClick={handleConfirmDelete}
                className="px-4 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-xs font-semibold disabled:opacity-50"
              >
                {processing ? 'Đang xóa...' : 'Xác nhận xóa'}
              </button>
            </div>
          </div>
        </div>
      )}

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
                Hệ thống sẽ đánh dấu <strong>{draftRows.length}</strong> mã seal sang trạng thái{' '}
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