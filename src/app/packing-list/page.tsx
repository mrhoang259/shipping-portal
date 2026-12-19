'use client';

import React, { useEffect, useState, useMemo, useRef } from 'react';
import Link from 'next/link';
import { supabase } from '@/lib/supabase';

type PackingListRow = {
  id: string;
  invoice_number: string;
  po_number: string;
  factory_po_number: string;
  file_name: string;
  file_path: string;
  file_size: number;
  status: 'active' | 'archived';
  note: string;
  uploaded_at: string;
  updated_at: string;
};

function formatFileSize(bytes: number): string {
  if (!bytes || bytes <= 0) return '0 KB';
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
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

function sanitizeStorageFileName(name: string): string {
  return name.replace(/[^a-zA-Z0-9._-]/g, '_');
}

export default function PackingListPage() {
  const [rows, setRows] = useState<PackingListRow[]>([]);
  const [loading, setLoading] = useState(true);
  const [activeTab, setActiveTab] = useState<'active' | 'archived'>('active');
  const [search, setSearch] = useState('');
  const [notice, setNotice] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  // Modal Upload
  const [showUpload, setShowUpload] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [upInvoice, setUpInvoice] = useState('');
  const [upPo, setUpPo] = useState('');
  const [upFactoryPo, setUpFactoryPo] = useState('');
  const [upNote, setUpNote] = useState('');
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Modal Edit (cho phep sua ca muc da luu tru)
  const [editingRow, setEditingRow] = useState<PackingListRow | null>(null);
  const [editInvoice, setEditInvoice] = useState('');
  const [editPo, setEditPo] = useState('');
  const [editFactoryPo, setEditFactoryPo] = useState('');
  const [editNote, setEditNote] = useState('');
  const [savingEdit, setSavingEdit] = useState(false);

  const showNotice = (type: 'ok' | 'err', text: string) => {
    setNotice({ type, text });
    window.setTimeout(() => {
      setNotice((curr) => (curr?.text === text ? null : curr));
    }, 4500);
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

  const filteredRows = useMemo(() => {
    const q = search.trim().toLowerCase();
    return rows.filter((r) => {
      if (r.status !== activeTab) return false;
      if (!q) return true;
      return (
        r.invoice_number.toLowerCase().includes(q) ||
        r.po_number.toLowerCase().includes(q) ||
        r.factory_po_number.toLowerCase().includes(q) ||
        r.file_name.toLowerCase().includes(q) ||
        r.note.toLowerCase().includes(q)
      );
    });
  }, [rows, activeTab, search]);

  const activeCount = useMemo(() => rows.filter((r) => r.status === 'active').length, [rows]);
  const archivedCount = useMemo(() => rows.filter((r) => r.status === 'archived').length, [rows]);

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0] ?? null;
    setSelectedFile(file);
    if (file) {
      const invMatch = file.name.match(/ON-WSV\d+/i);
      if (invMatch && !upInvoice) setUpInvoice(invMatch[0].toUpperCase());
      const wsvPoMatch = file.name.match(/WSV\d+[A-Z]?/i);
      if (wsvPoMatch && !upFactoryPo) setUpFactoryPo(wsvPoMatch[0].toUpperCase());
    }
  };

  const resetUploadModal = () => {
    setSelectedFile(null);
    setUpInvoice('');
    setUpPo('');
    setUpFactoryPo('');
    setUpNote('');
    if (fileInputRef.current) fileInputRef.current.value = '';
    setShowUpload(false);
  };

  const handleUpload = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedFile) {
      showNotice('err', 'Vui lòng chọn file Excel Packing List (.xlsx / .xls).');
      return;
    }
    setUploading(true);
    try {
      const timestamp = Date.now();
      const safeName = sanitizeStorageFileName(selectedFile.name);
      const storagePath = `${timestamp}_${safeName}`;

      const { error: upErr } = await supabase.storage
        .from('packing-lists')
        .upload(storagePath, selectedFile, {
          cacheControl: '3600',
          upsert: false,
          contentType: selectedFile.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        });
      if (upErr) throw upErr;

      const { error: dbErr } = await supabase.from('packing_lists').insert({
        invoice_number: upInvoice.trim(),
        po_number: upPo.trim(),
        factory_po_number: upFactoryPo.trim(),
        file_name: selectedFile.name,
        file_path: storagePath,
        file_size: selectedFile.size,
        status: 'active',
        note: upNote.trim(),
      });
      if (dbErr) throw dbErr;

      showNotice('ok', `Đã tải lên "${selectedFile.name}".`);
      resetUploadModal();
      setActiveTab('active');
      await fetchRows();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Upload thất bại.';
      showNotice('err', msg);
    } finally {
      setUploading(false);
    }
  };

  const handleDownload = async (row: PackingListRow) => {
    try {
      const { data, error } = await supabase.storage
        .from('packing-lists')
        .download(row.file_path);
      if (error) throw error;

      const url = URL.createObjectURL(data);
      const a = document.createElement('a');
      a.href = url;
      a.download = row.file_name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      showNotice('ok', `Đang tải về "${row.file_name}".`);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Tải file thất bại.';
      showNotice('err', msg);
    }
  };

  const handleToggleStatus = async (row: PackingListRow) => {
    const nextStatus = row.status === 'active' ? 'archived' : 'active';
    try {
      const { error } = await supabase
        .from('packing_lists')
        .update({ status: nextStatus, updated_at: new Date().toISOString() })
        .eq('id', row.id);
      if (error) throw error;

      showNotice(
        'ok',
        nextStatus === 'archived'
          ? `Đã chuyển "${row.file_name}" sang Lưu trữ.`
          : `Đã khôi phục "${row.file_name}" về Đang theo dõi.`
      );
      await fetchRows();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Cập nhật trạng thái thất bại.';
      showNotice('err', msg);
    }
  };

  const handleDelete = async (row: PackingListRow) => {
    const ok = window.confirm(`Xóa vĩnh viễn file "${row.file_name}"?`);
    if (!ok) return;
    try {
      await supabase.storage.from('packing-lists').remove([row.file_path]);
      const { error } = await supabase.from('packing_lists').delete().eq('id', row.id);
      if (error) throw error;
      showNotice('ok', `Đã xóa "${row.file_name}".`);
      await fetchRows();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Xóa thất bại.';
      showNotice('err', msg);
    }
  };

  const openEditModal = (row: PackingListRow) => {
    setEditingRow(row);
    setEditInvoice(row.invoice_number);
    setEditPo(row.po_number);
    setEditFactoryPo(row.factory_po_number);
    setEditNote(row.note);
  };

  const handleSaveEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingRow) return;
    setSavingEdit(true);
    try {
      const { error } = await supabase
        .from('packing_lists')
        .update({
          invoice_number: editInvoice.trim(),
          po_number: editPo.trim(),
          factory_po_number: editFactoryPo.trim(),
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
      {/* Banner Header */}
      <div className="bg-slate-900 text-white shadow">
        <div className="max-w-7xl mx-auto px-6 py-5 flex flex-wrap items-center justify-between gap-4">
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
              Lưu trữ &amp; tải về nguyên bản file Excel Packing List gốc
            </p>
          </div>

          <div className="flex items-center gap-3">
            <button
              onClick={() => setShowUpload(true)}
              className="bg-emerald-500 hover:bg-emerald-600 text-white font-semibold px-4 py-2.5 rounded-lg text-sm shadow transition cursor-pointer"
            >
              + Upload Packing List
            </button>
          </div>
        </div>
      </div>

      {/* Main Content */}
      <div className="max-w-7xl mx-auto px-6 py-6">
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

        {/* Tabs & Search */}
        <div className="flex flex-wrap items-center justify-between gap-4 mb-4">
          <div className="flex items-center gap-2">
            <button
              onClick={() => setActiveTab('active')}
              className={`px-4 py-2 rounded-lg text-sm font-semibold transition cursor-pointer ${
                activeTab === 'active'
                  ? 'bg-slate-900 text-white'
                  : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-100'
              }`}
            >
              Đang theo dõi ({activeCount})
            </button>
            <button
              onClick={() => setActiveTab('archived')}
              className={`px-4 py-2 rounded-lg text-sm font-semibold transition cursor-pointer ${
                activeTab === 'archived'
                  ? 'bg-slate-900 text-white'
                  : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-100'
              }`}
            >
              Lưu trữ ({archivedCount})
            </button>
          </div>

          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Tìm Invoice, PO, WSV PO, tên file..."
            className="w-full sm:w-80 px-3.5 py-2 rounded-lg border border-slate-300 bg-white text-sm focus:outline-none focus:ring-2 focus:ring-slate-900"
          />
        </div>

        {/* Table */}
        <div className="bg-white border border-slate-200 rounded-xl shadow-sm overflow-x-auto">
          <table className="w-full text-sm text-left border-collapse">
            <thead>
              <tr className="bg-slate-800 text-white text-xs uppercase">
                <th className="px-4 py-3 text-center whitespace-nowrap">STT</th>
                <th className="px-4 py-3 whitespace-nowrap">Invoice Number</th>
                <th className="px-4 py-3 whitespace-nowrap">PO Number</th>
                <th className="px-4 py-3 whitespace-nowrap">WSV PO Number</th>
                <th className="px-4 py-3 whitespace-nowrap">Tên file gốc</th>
                <th className="px-4 py-3 text-right whitespace-nowrap">Dung lượng</th>
                <th className="px-4 py-3 whitespace-nowrap">Ngày upload</th>
                <th className="px-4 py-3 whitespace-nowrap">Ghi chú</th>
                <th className="px-4 py-3 text-center whitespace-nowrap">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              {loading ? (
                <tr>
                  <td colSpan={9} className="px-4 py-10 text-center text-slate-500">
                    Đang tải dữ liệu...
                  </td>
                </tr>
              ) : filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={9} className="px-4 py-10 text-center text-slate-500">
                    Chưa có file Packing List nào trong mục{' '}
                    <strong>{activeTab === 'active' ? 'Đang theo dõi' : 'Lưu trữ'}</strong>.
                  </td>
                </tr>
              ) : (
                filteredRows.map((row, idx) => (
                  <tr key={row.id} className="border-t border-slate-200 hover:bg-slate-50">
                    <td className="px-4 py-3 text-center text-slate-500">{idx + 1}</td>
                    <td className="px-4 py-3 font-medium whitespace-nowrap">{row.invoice_number || '-'}</td>
                    <td className="px-4 py-3 whitespace-nowrap">{row.po_number || '-'}</td>
                    <td className="px-4 py-3 whitespace-nowrap">{row.factory_po_number || '-'}</td>
                    <td className="px-4 py-3 font-medium text-slate-800 whitespace-nowrap">{row.file_name}</td>
                    <td className="px-4 py-3 text-right text-slate-600 whitespace-nowrap">
                      {formatFileSize(row.file_size)}
                    </td>
                    <td className="px-4 py-3 text-slate-600 whitespace-nowrap">
                      {formatDateTime(row.uploaded_at)}
                    </td>
                    <td className="px-4 py-3 text-slate-600 max-w-xs truncate">{row.note || '-'}</td>
                    <td className="px-4 py-3 whitespace-nowrap">
                      <div className="flex items-center justify-center gap-2">
                        <button
                          onClick={() => handleDownload(row)}
                          className="px-2.5 py-1 rounded bg-blue-600 hover:bg-blue-700 text-white text-xs font-medium cursor-pointer"
                        >
                          Tải về
                        </button>
                        <button
                          onClick={() => openEditModal(row)}
                          className="px-2.5 py-1 rounded bg-slate-200 hover:bg-slate-300 text-slate-800 text-xs font-medium cursor-pointer"
                        >
                          Sửa
                        </button>
                        <button
                          onClick={() => handleToggleStatus(row)}
                          className="px-2.5 py-1 rounded bg-amber-100 hover:bg-amber-200 text-amber-800 text-xs font-medium cursor-pointer"
                        >
                          {row.status === 'active' ? 'Lưu trữ' : 'Khôi phục'}
                        </button>
                        <button
                          onClick={() => handleDelete(row)}
                          className="px-2.5 py-1 rounded bg-red-100 hover:bg-red-200 text-red-700 text-xs font-medium cursor-pointer"
                        >
                          Xóa
                        </button>
                      </div>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Modal Upload */}
      {showUpload && (
        <div className="fixed inset-0 bg-black/40 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-xl shadow-xl w-full max-w-lg p-6">
            <h2 className="text-lg font-bold mb-4">Upload Packing List</h2>
            <form onSubmit={handleUpload} className="space-y-4">
              <div>
                <label className="block text-sm font-medium mb-1">Chọn file Excel (.xlsx / .xls) *</label>
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".xlsx,.xls,.xlsm"
                  onChange={handleFileChange}
                  required
                  className="w-full text-sm border border-slate-300 rounded-lg p-2"
                />
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-sm font-medium mb-1">Invoice Number</label>
                  <input
                    type="text"
                    value={upInvoice}
                    onChange={(e) => setUpInvoice(e.target.value)}
                    placeholder="VD: ON-WSV260037"
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium mb-1">WSV PO Number</label>
                  <input
                    type="text"
                    value={upFactoryPo}
                    onChange={(e) => setUpFactoryPo(e.target.value)}
                    placeholder="VD: WSV26060018"
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
                  />
                </div>
              </div>
              <div>
                <label className="block text-sm font-medium mb-1">PO Number</label>
                <input
                  type="text"
                  value={upPo}
                  onChange={(e) => setUpPo(e.target.value)}
                  placeholder="VD: PO380107939"
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
                />
              </div>
              <div>
                <label className="block text-sm font-medium mb-1">Ghi chú</label>
                <textarea
                  rows={2}
                  value={upNote}
                  onChange={(e) => setUpNote(e.target.value)}
                  placeholder="Ghi chú thêm (nếu có)"
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
                />
              </div>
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
                  disabled={uploading}
                  className="px-4 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-semibold disabled:opacity-60 cursor-pointer"
                >
                  {uploading ? 'Đang upload...' : 'Tải lên'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Modal Edit */}
      {editingRow && (
        <div className="fixed inset-0 bg-black/40 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-xl shadow-xl w-full max-w-lg p-6">
            <h2 className="text-lg font-bold mb-1">Sửa thông tin Packing List</h2>
            <p className="text-xs text-slate-500 mb-4">{editingRow.file_name}</p>
            <form onSubmit={handleSaveEdit} className="space-y-4">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-sm font-medium mb-1">Invoice Number</label>
                  <input
                    type="text"
                    value={editInvoice}
                    onChange={(e) => setEditInvoice(e.target.value)}
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium mb-1">WSV PO Number</label>
                  <input
                    type="text"
                    value={editFactoryPo}
                    onChange={(e) => setEditFactoryPo(e.target.value)}
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"
                  />
                </div>
              </div>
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