'use client';

import React, { useEffect, useState, useMemo, useRef } from 'react';
import Link from 'next/link';
import ExcelJS from 'exceljs';
import { supabase } from '@/lib/supabase';

type PackingListRow = {
  id: string;
  invoice_number: string;
  po_number: string;
  factory_po_number: string;
  color: string;
  qty: number;
  ctns: number;
  nw: number;
  gw: number;
  cbm: number;
  file_name: string;
  file_path: string;
  file_size: number;
  status: 'active' | 'archived';
  note: string;
  uploaded_at: string;
  updated_at: string;
};

type ParsedPklData = {
  po_number: string;
  factory_po_number: string;
  color: string;
  qty: number;
  ctns: number;
  nw: number;
  gw: number;
  cbm: number;
};

function getCellPrimitive(value: ExcelJS.CellValue): string | number | null {
  if (value === null || value === undefined) return null;
  if (typeof value === 'object') {
    if ('result' in value && value.result !== undefined && value.result !== null) {
      return typeof value.result === 'number' || typeof value.result === 'string'
        ? value.result
        : String(value.result);
    }
    if ('richText' in value && Array.isArray(value.richText)) {
      return value.richText.map((t) => t.text).join('');
    }
    if ('text' in value && value.text !== undefined) {
      return String(value.text);
    }
    return null;
  }
  if (typeof value === 'number' || typeof value === 'string') return value;
  return String(value);
}

function toNum(value: ExcelJS.CellValue): number {
  const p = getCellPrimitive(value);
  if (p === null || p === '') return 0;
  if (typeof p === 'number') return Number.isFinite(p) ? p : 0;
  const cleaned = String(p).replace(/,/g, '').trim();
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function toStr(value: ExcelJS.CellValue): string {
  const p = getCellPrimitive(value);
  if (p === null) return '';
  return String(p).trim();
}

async function parsePackingListBuffer(buffer: ArrayBuffer): Promise<ParsedPklData> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);

  const ws =
    wb.getWorksheet('Template') ||
    wb.worksheets.find((s) => s.name.trim().toLowerCase() === 'template') ||
    wb.worksheets[0];

  const result: ParsedPklData = {
    po_number: '',
    factory_po_number: '',
    color: '',
    qty: 0,
    ctns: 0,
    nw: 0,
    gw: 0,
    cbm: 0,
  };

  if (!ws) return result;

  const maxRow = Math.min(ws.rowCount || 60, 120);
  const maxCol = Math.min(ws.columnCount || 40, 60);

  let poRow = 0;
  let poCol = 0;
  let factoryPoCol = 0;
  let summaryHeaderRow = 0;
  let totalCol = 0;
  let labelCol = 4;
  let colorRow = 0;
  let colorCol = 0;

  for (let r = 1; r <= maxRow; r++) {
    const row = ws.getRow(r);
    for (let c = 1; c <= maxCol; c++) {
      const txt = toStr(row.getCell(c).value).toLowerCase();
      if (!txt) continue;

      if (!poRow && txt.includes('customer po')) {
        poRow = r;
        poCol = c;
        summaryHeaderRow = r;
      }
      if (!factoryPoCol && txt.includes('factory po')) {
        factoryPoCol = c;
      }
      if (summaryHeaderRow === r && !totalCol && txt === 'total') {
        totalCol = c;
      }
      if (!labelCol && txt === 'size') {
        labelCol = c;
      }
      if (!colorRow && txt === 'color') {
        colorRow = r;
        colorCol = c;
      }
    }
  }

  if (poRow > 0 && poCol > 0) {
    result.po_number = toStr(ws.getRow(poRow + 1).getCell(poCol).value);
  }
  if (poRow > 0 && factoryPoCol > 0) {
    result.factory_po_number = toStr(ws.getRow(poRow + 1).getCell(factoryPoCol).value);
  }

  if (summaryHeaderRow > 0 && totalCol > 0) {
    for (let r = summaryHeaderRow + 1; r <= summaryHeaderRow + 8; r++) {
      const label = toStr(ws.getRow(r).getCell(labelCol).value).toLowerCase();
      const val = toNum(ws.getRow(r).getCell(totalCol).value);
      if (label.includes('quantity')) result.qty = val;
      else if (label.includes('carton')) result.ctns = val;
      else if (label.includes('net weight')) result.nw = val;
      else if (label.includes('gross weight')) result.gw = val;
      else if (label.includes('volume') || label.includes('cbm')) result.cbm = val;
    }
  }

  if (colorRow > 0 && colorCol > 0) {
    for (let r = colorRow + 1; r <= maxRow; r++) {
      const val = toStr(ws.getRow(r).getCell(colorCol).value);
      if (val) {
        result.color = val;
        break;
      }
    }
  }

  if (!result.po_number) result.po_number = toStr(ws.getCell('A8').value);
  if (!result.factory_po_number) result.factory_po_number = toStr(ws.getCell('B8').value);
  if (!result.qty) result.qty = toNum(ws.getCell('AA8').value);
  if (!result.ctns) result.ctns = toNum(ws.getCell('AA9').value);
  if (!result.nw) result.nw = toNum(ws.getCell('AA10').value);
  if (!result.gw) result.gw = toNum(ws.getCell('AA11').value);
  if (!result.cbm) result.cbm = toNum(ws.getCell('AA12').value);

  result.nw = Number(result.nw.toFixed(3));
  result.gw = Number(result.gw.toFixed(3));
  result.cbm = Number(result.cbm.toFixed(4));

  return result;
}

function formatDateTime(iso: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  const dd = String(d.getDate()).padStart(2, '0');
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const mmm = months[d.getMonth()];
  const yyyy = d.getFullYear();
  const hh = String(d.getHours()).padStart(2, '0');
  const mm = String(d.getMinutes()).padStart(2, '0');
  return `${dd}-${mmm}-${yyyy} ${hh}:${mm}`;
}

function formatNum(val: number | null | undefined, digits = 0): string {
  if (val === null || val === undefined || Number.isNaN(Number(val))) return '-';
  const num = Number(val);
  if (num === 0) return '-';
  return digits > 0
    ? num.toLocaleString('en-US', { minimumFractionDigits: digits, maximumFractionDigits: digits })
    : num.toLocaleString('en-US');
}

function estimateTextWidthPt(text: string): number {
  let w = 0;
  for (const ch of text) {
    if (ch >= 'A' && ch <= 'Z') w += 7.2;
    else if (ch >= '0' && ch <= '9') w += 6.2;
    else if (ch === '.' || ch === ',' || ch === ':' || ch === ' ' || ch === '-') w += 3.5;
    else w += 6.0;
  }
  return w;
}

function calcColumnWidthPt(values: string[]): number {
  let maxW = 0;
  for (const v of values) {
    const w = estimateTextWidthPt(v || '');
    if (w > maxW) maxW = w;
  }
  // Cong thuc: chuoi data dai nhat + 15pt (khong tinh header)
  return Math.max(Math.ceil(maxW + 15), 32);
}
function sanitizeStorageFileName(name: string): string {
  return name.replace(/[^a-zA-Z0-9._-]/g, '_');
}

export default function PackingListPage() {
  const [rows, setRows] = useState<PackingListRow[]>([]);
  const [loading, setLoading] = useState(true);
  const [activeTab, setActiveTab] = useState<'active' | 'archived'>('active');
  const [search, setSearch] = useState('');
  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const [notice, setNotice] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);
  const [busyAction, setBusyAction] = useState(false);

  const [showUpload, setShowUpload] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [selectedFiles, setSelectedFiles] = useState<File[]>([]);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [editingRow, setEditingRow] = useState<PackingListRow | null>(null);
  const [editPo, setEditPo] = useState('');
  const [editFactoryPo, setEditFactoryPo] = useState('');
  const [editColor, setEditColor] = useState('');
  const [editQty, setEditQty] = useState('');
  const [editCtns, setEditCtns] = useState('');
  const [editNw, setEditNw] = useState('');
  const [editGw, setEditGw] = useState('');
  const [editCbm, setEditCbm] = useState('');
  const [editNote, setEditNote] = useState('');
  const [savingEdit, setSavingEdit] = useState(false);

  const showNotice = (type: 'ok' | 'err', text: string) => {
    setNotice({ type, text });
    window.setTimeout(() => {
      setNotice((curr) => (curr?.text === text ? null : curr));
    }, 5000);
  };

  const fetchRows = async () => {
    setLoading(true);
    try {
      const { data, error } = await supabase
        .from('packing_lists')
        .select('*')
        .order('uploaded_at', { ascending: false });
      if (error) throw error;
      setRows((data ?? []) as PackingListRow[]);
      setSelectedIds([]);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Không tải được danh sách Packing List';
      showNotice('err', msg);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchRows();
  }, []);

  // Ho tro tim 1 tu khoa hoac dan ca danh sach PO cach nhau boi dau phay / khoang trang / ;
  const filteredRows = useMemo(() => {
    const raw = search.trim().toLowerCase();
    const tokens = raw
      ? raw.split(/[\s,;]+/).map((t) => t.trim()).filter(Boolean)
      : [];

    return rows.filter((r) => {
      if (r.status !== activeTab) return false;
      if (tokens.length === 0) return true;
      const haystack = [
        r.po_number || '',
        r.factory_po_number || '',
        r.color || '',
        r.file_name || '',
        r.note || '',
      ]
        .join(' ')
        .toLowerCase();
      return tokens.some((tok) => haystack.includes(tok));
    });
  }, [rows, activeTab, search]);

  const colWidths = useMemo(() => {
    const list = filteredRows;
    return {
      stt: calcColumnWidthPt(list.map((_, i) => String(i + 1))),
      po: calcColumnWidthPt(list.map((r) => r.po_number || '-')),
      factoryPo: calcColumnWidthPt(list.map((r) => r.factory_po_number || '-')),
      color: calcColumnWidthPt(list.map((r) => r.color || '-')),
      qty: calcColumnWidthPt(list.map((r) => formatNum(r.qty, 0))),
      ctns: calcColumnWidthPt(list.map((r) => formatNum(r.ctns, 0))),
      nw: calcColumnWidthPt(list.map((r) => formatNum(r.nw, 2))),
      gw: calcColumnWidthPt(list.map((r) => formatNum(r.gw, 2))),
      cbm: calcColumnWidthPt(list.map((r) => formatNum(r.cbm, 3))),
      fileName: calcColumnWidthPt(list.map((r) => r.file_name || '-')),
      uploadedAt: calcColumnWidthPt(list.map((r) => formatDateTime(r.uploaded_at))),
    };
  }, [filteredRows]);
  const activeCount = useMemo(() => rows.filter((r) => r.status === 'active').length, [rows]);
  const archivedCount = useMemo(() => rows.filter((r) => r.status === 'archived').length, [rows]);

  const allFilteredSelected =
    filteredRows.length > 0 && filteredRows.every((r) => selectedIds.includes(r.id));

  const selectedRows = useMemo(
    () => rows.filter((r) => selectedIds.includes(r.id)),
    [rows, selectedIds]
  );

  const toggleSelectAll = () => {
    if (allFilteredSelected) {
      setSelectedIds([]);
    } else {
      setSelectedIds(filteredRows.map((r) => r.id));
    }
  };

  const toggleSelectOne = (id: string) => {
    setSelectedIds((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]
    );
  };

  const handleTabChange = (tab: 'active' | 'archived') => {
    setActiveTab(tab);
    setSelectedIds([]);
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    setSelectedFiles(Array.from(e.target.files ?? []));
  };

  const resetUploadModal = () => {
    setSelectedFiles([]);
    if (fileInputRef.current) fileInputRef.current.value = '';
    setShowUpload(false);
  };

  const handleUpload = async (e: React.FormEvent) => {
    e.preventDefault();
    if (selectedFiles.length === 0) {
      showNotice('err', 'Vui lòng chọn ít nhất 1 file Excel Packing List (.xlsx).');
      return;
    }
    setUploading(true);
    let okCount = 0;
    const failedNames: string[] = [];

    try {
      for (let i = 0; i < selectedFiles.length; i++) {
        const file = selectedFiles[i];
        try {
          const buffer = await file.arrayBuffer();
          const parsed = await parsePackingListBuffer(buffer);

          const timestamp = Date.now() + i;
          const safeName = sanitizeStorageFileName(file.name);
          const storagePath = `${timestamp}_${safeName}`;

          const { error: upErr } = await supabase.storage
            .from('packing-lists')
            .upload(storagePath, file, {
              cacheControl: '3600',
              upsert: false,
              contentType: file.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            });
          if (upErr) throw upErr;

          const { error: dbErr } = await supabase.from('packing_lists').insert({
            invoice_number: '',
            po_number: parsed.po_number,
            factory_po_number: parsed.factory_po_number,
            color: parsed.color,
            qty: parsed.qty,
            ctns: parsed.ctns,
            nw: parsed.nw,
            gw: parsed.gw,
            cbm: parsed.cbm,
            file_name: file.name,
            file_path: storagePath,
            file_size: file.size,
            status: 'active',
            note: '',
          });
          if (dbErr) throw dbErr;
          okCount++;
        } catch {
          failedNames.push(file.name);
        }
      }

      if (failedNames.length === 0) {
        showNotice('ok', `Đã tải lên và đọc dữ liệu thành công ${okCount} file Packing List.`);
      } else {
        showNotice('err', `Thành công ${okCount} file, lỗi ${failedNames.length} file: ${failedNames.join(', ')}`);
      }
      resetUploadModal();
      setActiveTab('active');
      await fetchRows();
    } finally {
      setUploading(false);
    }
  };

  const handleBulkDownload = async () => {
    if (selectedRows.length === 0) return;
    setBusyAction(true);
    let okCount = 0;
    try {
      for (const row of selectedRows) {
        try {
          const { data, error } = await supabase.storage
            .from('packing-lists')
            .download(row.file_path);
          if (error || !data) continue;
          const url = URL.createObjectURL(data);
          const a = document.createElement('a');
          a.href = url;
          a.download = row.file_name;
          document.body.appendChild(a);
          a.click();
          a.remove();
          URL.revokeObjectURL(url);
          okCount++;
          await new Promise((r) => setTimeout(r, 250));
        } catch {
          // Bo qua file loi don le
        }
      }
      showNotice('ok', `Đã tải về ${okCount}/${selectedRows.length} file.`);
    } finally {
      setBusyAction(false);
    }
  };

  const handleBulkToggleStatus = async () => {
    if (selectedRows.length === 0) return;
    const nextStatus = activeTab === 'active' ? 'archived' : 'active';
    setBusyAction(true);
    try {
      const ids = selectedRows.map((r) => r.id);
      const { error } = await supabase
        .from('packing_lists')
        .update({ status: nextStatus, updated_at: new Date().toISOString() })
        .in('id', ids);
      if (error) throw error;

      showNotice(
        'ok',
        nextStatus === 'archived'
          ? `Đã chuyển ${ids.length} file sang Lưu trữ.`
          : `Đã khôi phục ${ids.length} file về Đang theo dõi.`
      );
      await fetchRows();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Cập nhật trạng thái thất bại.';
      showNotice('err', msg);
    } finally {
      setBusyAction(false);
    }
  };

  const handleBulkDelete = async () => {
    if (selectedRows.length === 0) return;
    const ok = window.confirm(`Xóa vĩnh viễn ${selectedRows.length} file Packing List đã chọn?`);
    if (!ok) return;
    setBusyAction(true);
    try {
      const paths = selectedRows.map((r) => r.file_path);
      const ids = selectedRows.map((r) => r.id);
      await supabase.storage.from('packing-lists').remove(paths);
      const { error } = await supabase.from('packing_lists').delete().in('id', ids);
      if (error) throw error;
      showNotice('ok', `Đã xóa ${ids.length} file Packing List.`);
      await fetchRows();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Xóa thất bại.';
      showNotice('err', msg);
    } finally {
      setBusyAction(false);
    }
  };

  const openEditSelected = () => {
    if (selectedRows.length !== 1) return;
    const row = selectedRows[0];
    setEditingRow(row);
    setEditPo(row.po_number || '');
    setEditFactoryPo(row.factory_po_number || '');
    setEditColor(row.color || '');
    setEditQty(row.qty ? String(row.qty) : '');
    setEditCtns(row.ctns ? String(row.ctns) : '');
    setEditNw(row.nw ? String(row.nw) : '');
    setEditGw(row.gw ? String(row.gw) : '');
    setEditCbm(row.cbm ? String(row.cbm) : '');
    setEditNote(row.note || '');
  };

  const handleSaveEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingRow) return;
    setSavingEdit(true);
    try {
      const { error } = await supabase
        .from('packing_lists')
        .update({
          po_number: editPo.trim(),
          factory_po_number: editFactoryPo.trim(),
          color: editColor.trim(),
          qty: Number(editQty) || 0,
          ctns: Number(editCtns) || 0,
          nw: Number(editNw) || 0,
          gw: Number(editGw) || 0,
          cbm: Number(editCbm) || 0,
          note: editNote.trim(),
          updated_at: new Date().toISOString(),
        })
        .eq('id', editingRow.id);
      if (error) throw error;

      showNotice('ok', `Đã cập nhật "${editingRow.file_name}".`);
      setEditingRow(null);
      await fetchRows();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Cập nhật thất bại.';
      showNotice('err', msg);
    } finally {
      setSavingEdit(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <div className="bg-slate-900 text-white shadow">
        <div className="max-w-[96vw] mx-auto px-5 py-4 flex flex-wrap items-center justify-between gap-4">
          <div>
            <div className="flex items-center gap-3 text-xs text-slate-300 mb-1">
              <Link href="/" className="hover:text-white underline-offset-2 hover:underline">
                Trang chủ
              </Link>
              <span>/</span>
              <Link href="/load-plan" className="hover:text-white underline-offset-2 hover:underline">
                Load Plan
              </Link>
              <span>/</span>
              <span className="text-white font-medium">Packing List</span>
            </div>
            <h1 className="text-2xl font-bold tracking-wide">PACKING LIST</h1>
            <p className="text-sm text-slate-300">
              Đọc dữ liệu trực tiếp từ sheet Template &amp; tải về nguyên bản file Excel gốc
            </p>
          </div>

          <button
            onClick={() => setShowUpload(true)}
            className="bg-emerald-500 hover:bg-emerald-600 text-white font-semibold px-4 py-2.5 rounded-lg text-sm shadow transition cursor-pointer"
          >
            + Upload Packing List
          </button>
        </div>
      </div>

      <div className="max-w-[96vw] mx-auto px-5 py-5">
        {notice && (
          <div
            className={`mb-4 px-4 py-2.5 rounded-lg text-sm font-medium border ${
              notice.type === 'ok'
                ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                : 'bg-red-50 text-red-800 border-red-200'
            }`}
          >
            {notice.text}
          </div>
        )}

        {/* Tabs, Bulk Actions Bar & Search */}
        <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
          <div className="flex flex-wrap items-center gap-2">
            <button
              onClick={() => handleTabChange('active')}
              className={`px-4 py-2 rounded-lg text-sm font-semibold transition cursor-pointer ${
                activeTab === 'active'
                  ? 'bg-slate-900 text-white'
                  : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-100'
              }`}
            >
              Đang theo dõi ({activeCount})
            </button>
            <button
              onClick={() => handleTabChange('archived')}
              className={`px-4 py-2 rounded-lg text-sm font-semibold transition cursor-pointer ${
                activeTab === 'archived'
                  ? 'bg-slate-900 text-white'
                  : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-100'
              }`}
            >
              Lưu trữ ({archivedCount})
            </button>

            {selectedRows.length > 0 && (
              <div className="flex items-center gap-2 ml-2 pl-3 border-l border-slate-300">
                <span className="text-xs font-semibold text-slate-700">
                  Đã chọn {selectedRows.length}:
                </span>
                <button
                  onClick={handleBulkDownload}
                  disabled={busyAction}
                  className="px-3 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold disabled:opacity-60 cursor-pointer"
                >
                  Tải về ({selectedRows.length})
                </button>
                <button
                  onClick={openEditSelected}
                  disabled={busyAction || selectedRows.length !== 1}
                  title={selectedRows.length !== 1 ? 'Chỉ chọn 1 dòng để sửa' : 'Sửa thông tin'}
                  className="px-3 py-1.5 rounded-lg bg-slate-200 hover:bg-slate-300 text-slate-800 text-xs font-semibold disabled:opacity-40 cursor-pointer"
                >
                  Sửa
                </button>
                <button
                  onClick={handleBulkToggleStatus}
                  disabled={busyAction}
                  className="px-3 py-1.5 rounded-lg bg-amber-100 hover:bg-amber-200 text-amber-800 text-xs font-semibold disabled:opacity-60 cursor-pointer"
                >
                  {activeTab === 'active' ? 'Lưu trữ' : 'Khôi phục'}
                </button>
                <button
                  onClick={handleBulkDelete}
                  disabled={busyAction}
                  className="px-3 py-1.5 rounded-lg bg-red-100 hover:bg-red-200 text-red-700 text-xs font-semibold disabled:opacity-60 cursor-pointer"
                >
                  Xóa
                </button>
                <button
                  onClick={() => setSelectedIds([])}
                  className="px-2 py-1.5 text-xs text-slate-500 hover:text-slate-800 cursor-pointer"
                >
                  Bỏ chọn
                </button>
              </div>
            )}
          </div>

          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Tìm PO hoặc dán list PO (cách nhau dấu phẩy/cách)..."
            className="w-full sm:w-96 px-3.5 py-2 rounded-lg border border-slate-300 bg-white text-sm focus:outline-none focus:ring-2 focus:ring-slate-900"
          />
        </div>

        {/* Table */}
        <div className="flex justify-center"><div className="inline-block max-w-full bg-white border border-slate-200 rounded-xl shadow-sm overflow-x-auto align-top">
          <table className="text-xs text-left border-collapse table-fixed">
            <thead>
              <tr className="bg-slate-800 text-white text-[11px] uppercase leading-tight">
                <th className="px-1.5 py-2.5 text-center align-middle" style={{ width: '32pt' }}>
                  <input
                    type="checkbox"
                    checked={allFilteredSelected}
                    onChange={toggleSelectAll}
                    className="w-3.5 h-3.5 accent-emerald-500 cursor-pointer"
                  />
                </th>
                <th className="px-1.5 py-2.5 text-center align-middle whitespace-normal break-words" style={{ width: `${colWidths.stt}pt` }}>
                  STT
                </th>
                <th className="px-1.5 py-2.5 text-center align-middle whitespace-normal break-words" style={{ width: `${colWidths.po}pt` }}>
                  PO Number
                </th>
                <th className="px-1.5 py-2.5 text-center align-middle whitespace-normal break-words" style={{ width: `${colWidths.factoryPo}pt` }}>
                  Factory PO
                </th>
                <th className="px-1.5 py-2.5 text-center align-middle whitespace-normal break-words" style={{ width: `${colWidths.color}pt` }}>
                  Color
                </th>
                <th className="px-1.5 py-2.5 text-center align-middle whitespace-normal break-words" style={{ width: `${colWidths.qty}pt` }}>
                  QTY
                </th>
                <th className="px-1.5 py-2.5 text-center align-middle whitespace-normal break-words" style={{ width: `${colWidths.ctns}pt` }}>
                  CTNS
                </th>
                <th className="px-1.5 py-2.5 text-center align-middle whitespace-normal break-words" style={{ width: `${colWidths.nw}pt` }}>
                  N.W
                </th>
                <th className="px-1.5 py-2.5 text-center align-middle whitespace-normal break-words" style={{ width: `${colWidths.gw}pt` }}>
                  G.W
                </th>
                <th className="px-1.5 py-2.5 text-center align-middle whitespace-normal break-words" style={{ width: `${colWidths.cbm}pt` }}>
                  CBM
                </th>
                <th className="px-1.5 py-2.5 text-center align-middle whitespace-normal break-words" style={{ width: `${colWidths.fileName}pt` }}>
                  Tên file
                </th>
                <th className="px-1.5 py-2.5 text-center align-middle whitespace-normal break-words" style={{ width: `${colWidths.uploadedAt}pt` }}>
                  Ngày upload
                </th>
                <th className="px-2 py-2.5 text-center align-middle whitespace-normal break-words w-auto min-w-[60pt]">
                  Ghi chú
                </th>
              </tr>
            </thead>
            <tbody>
              {loading ? (
                <tr>
                  <td colSpan={13} className="px-4 py-10 text-center text-slate-500">
                    Đang tải dữ liệu...
                  </td>
                </tr>
              ) : filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={13} className="px-4 py-10 text-center text-slate-500">
                    Chưa có file Packing List nào phù hợp trong mục{' '}
                    <strong>{activeTab === 'active' ? 'Đang theo dõi' : 'Lưu trữ'}</strong>.
                  </td>
                </tr>
              ) : (
                filteredRows.map((row, idx) => {
                  const isSelected = selectedIds.includes(row.id);
                  return (
                    <tr
                      key={row.id}
                      onClick={() => toggleSelectOne(row.id)}
                      className={`border-t border-slate-200 cursor-pointer transition ${
                        isSelected ? 'bg-emerald-50/70' : 'hover:bg-slate-50'
                      }`}
                    >
                      <td
                        className="px-1.5 py-2 text-center"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <input
                          type="checkbox"
                          checked={isSelected}
                          onChange={() => toggleSelectOne(row.id)}
                          className="w-3.5 h-3.5 accent-emerald-500 cursor-pointer"
                        />
                      </td>
                      <td className="px-1.5 py-2 text-center text-slate-500 whitespace-nowrap">{idx + 1}</td>
                      <td className="px-1.5 py-2 font-medium whitespace-nowrap">{row.po_number || '-'}</td>
                      <td className="px-1.5 py-2 whitespace-nowrap">{row.factory_po_number || '-'}</td>
                      <td className="px-1.5 py-2 whitespace-nowrap">{row.color || '-'}</td>
                      <td className="px-1.5 py-2 text-right whitespace-nowrap">{formatNum(row.qty, 0)}</td>
                      <td className="px-1.5 py-2 text-right whitespace-nowrap">{formatNum(row.ctns, 0)}</td>
                      <td className="px-1.5 py-2 text-right whitespace-nowrap">{formatNum(row.nw, 2)}</td>
                      <td className="px-1.5 py-2 text-right whitespace-nowrap">{formatNum(row.gw, 2)}</td>
                      <td className="px-1.5 py-2 text-right whitespace-nowrap">{formatNum(row.cbm, 3)}</td>
                      <td className="px-1.5 py-2 font-medium text-slate-800 whitespace-nowrap">{row.file_name}</td>
                      <td className="px-1.5 py-2 text-slate-600 whitespace-nowrap">
                        {formatDateTime(row.uploaded_at)}
                      </td>
                      <td className="px-2 py-2 text-slate-600 whitespace-normal break-words">
                        {row.note || '-'}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
        </div>
      </div>
      {/* Modal Upload */}
      {showUpload && (
        <div className="fixed inset-0 bg-black/40 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-xl shadow-xl w-full max-w-lg p-6">
            <h2 className="text-lg font-bold mb-1">Upload Packing List</h2>
            <p className="text-xs text-slate-500 mb-4">
              Chọn 1 hoặc nhiều file Excel (.xlsx). Dữ liệu được đọc trực tiếp từ bảng Summary (cột TOTAL) trong sheet <strong>Template</strong>.
            </p>
            <form onSubmit={handleUpload} className="space-y-4">
              <div>
                <input
                  ref={fileInputRef}
                  type="file"
                  multiple
                  accept=".xlsx,.xls,.xlsm"
                  onChange={handleFileChange}
                  required
                  className="w-full text-sm border border-slate-300 rounded-lg p-2.5 cursor-pointer"
                />
              </div>

              {selectedFiles.length > 0 && (
                <div className="bg-slate-50 border border-slate-200 rounded-lg p-3 max-h-48 overflow-y-auto">
                  <div className="text-xs font-semibold text-slate-700 mb-1.5">
                    Đã chọn {selectedFiles.length} file:
                  </div>
                  <ul className="space-y-1 text-xs text-slate-600">
                    {selectedFiles.map((f, idx) => (
                      <li key={`${f.name}-${idx}`} className="truncate">
                        {idx + 1}. {f.name}
                      </li>
                    ))}
                  </ul>
                </div>
              )}

              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={resetUploadModal}
                  className="px-4 py-2 rounded-lg border border-slate-300 text-sm font-medium hover:bg-slate-100 cursor-pointer"
                >
                  Hủy
                </button>
                <button
                  type="submit"
                  disabled={uploading || selectedFiles.length === 0}
                  className="px-4 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-semibold disabled:opacity-60 cursor-pointer"
                >
                  {uploading ? 'Đang đọc & tải lên...' : `Tải lên (${selectedFiles.length})`}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Modal Edit */}
      {editingRow && (
        <div className="fixed inset-0 bg-black/40 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-xl shadow-xl w-full max-w-xl p-6 max-h-[90vh] overflow-y-auto">
            <h2 className="text-lg font-bold mb-1">Sửa thông tin Packing List</h2>
            <p className="text-xs text-slate-500 mb-4">{editingRow.file_name}</p>
            <form onSubmit={handleSaveEdit} className="space-y-4">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-sm font-medium mb-1">PO Number</label>
                  <input
                    type="text"
                    value={editPo}
                    onChange={(e) => setEditPo(e.target.value)}
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium mb-1">Factory PO</label>
                  <input
                    type="text"
                    value={editFactoryPo}
                    onChange={(e) => setEditFactoryPo(e.target.value)}
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
                  />
                </div>
              </div>
              <div>
                <label className="block text-sm font-medium mb-1">Color</label>
                <input
                  type="text"
                  value={editColor}
                  onChange={(e) => setEditColor(e.target.value)}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
                />
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-5 gap-3">
                <div>
                  <label className="block text-xs font-medium mb-1">QTY</label>
                  <input
                    type="number"
                    step="any"
                    value={editQty}
                    onChange={(e) => setEditQty(e.target.value)}
                    className="w-full px-2.5 py-2 border border-slate-300 rounded-lg text-sm"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium mb-1">CTNS</label>
                  <input
                    type="number"
                    step="any"
                    value={editCtns}
                    onChange={(e) => setEditCtns(e.target.value)}
                    className="w-full px-2.5 py-2 border border-slate-300 rounded-lg text-sm"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium mb-1">N.W</label>
                  <input
                    type="number"
                    step="any"
                    value={editNw}
                    onChange={(e) => setEditNw(e.target.value)}
                    className="w-full px-2.5 py-2 border border-slate-300 rounded-lg text-sm"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium mb-1">G.W</label>
                  <input
                    type="number"
                    step="any"
                    value={editGw}
                    onChange={(e) => setEditGw(e.target.value)}
                    className="w-full px-2.5 py-2 border border-slate-300 rounded-lg text-sm"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium mb-1">CBM</label>
                  <input
                    type="number"
                    step="any"
                    value={editCbm}
                    onChange={(e) => setEditCbm(e.target.value)}
                    className="w-full px-2.5 py-2 border border-slate-300 rounded-lg text-sm"
                  />
                </div>
              </div>
              <div>
                <label className="block text-sm font-medium mb-1">Ghi chú</label>
                <textarea
                  rows={2}
                  value={editNote}
                  onChange={(e) => setEditNote(e.target.value)}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
                />
              </div>
              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setEditingRow(null)}
                  className="px-4 py-2 rounded-lg border border-slate-300 text-sm font-medium hover:bg-slate-100 cursor-pointer"
                >
                  Hủy
                </button>
                <button
                  type="submit"
                  disabled={savingEdit}
                  className="px-4 py-2 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-sm font-semibold disabled:opacity-60 cursor-pointer"
                >
                  {savingEdit ? 'Đang lưu...' : 'Lưu thay đổi'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}