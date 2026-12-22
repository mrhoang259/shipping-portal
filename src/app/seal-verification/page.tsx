'use client';

import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import { supabase } from '@/lib/supabase';
import SealGeneratorTab from '@/components/SealGeneratorTab';
import { verifyAndConsumeSeals } from '@/lib/sealVerification';
import { ShieldCheck, Upload, Search, CheckCircle2, Package, AlertTriangle, RefreshCw, X, Download } from 'lucide-react';

interface SealRow {
  id: string;
  seal_number: string;
  orders_date: string | null;
  received_date: string | null;
  status: 'In Stock' | 'Used' | 'Transferred';
  released_date: string | null;
  truck_number: string | null;
  seal_type: string;
  remark: string | null;
  source_module: string | null;
  invoice_no: string | null;
}

function parseExcelDate(val: any): string | null {
  if (!val) return null;
  if (typeof val === 'number') {
    const d = XLSX.SSF.parse_date_code(val);
    if (!d) return null;
    const mm = String(d.m).padStart(2, '0');
    const dd = String(d.d).padStart(2, '0');
    return `${d.y}-${mm}-${dd}`;
  }
  const s = String(val).trim();
  if (!s || s === '-') return null;
  const parsed = new Date(s);
  if (isNaN(parsed.getTime())) return null;
  return parsed.toISOString().slice(0, 10);
}

export default function SealVerificationPage() {
  const [rows, setRows] = useState<SealRow[]>([]);
  const [loading, setLoading] = useState(true);
  const [uploading, setUploading] = useState(false);
  const [syncing, setSyncing] = useState(false);
  const [activeTab, setActiveTab] = useState<'tracking' | 'generator'>('tracking');
  const [syncWarnings, setSyncWarnings] = useState<string[]>([]);
  const [search, setSearch] = useState('');
  const [statusFilter, setStatusFilter] = useState<'ALL' | 'In Stock' | 'Used' | 'Transferred'>('ALL');
  const [transferring, setTransferring] = useState(false);
  const [showTransferModal, setShowTransferModal] = useState(false);
  const [transferReason, setTransferReason] = useState('Transferred to Factory 2');
  const [selectedSeals, setSelectedSeals] = useState<string[]>([]);
  const [typeFilter, setTypeFilter] = useState<string>('ALL');
  const [toast, setToast] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  useEffect(() => {
    if (!toast) return;
    const timer = setTimeout(() => setToast(null), 3000);
    return () => clearTimeout(timer);
  }, [toast]);
  const fileRef = useRef<HTMLInputElement | null>(null);

  const handleExportExcel = () => {
    if (filtered.length === 0) {
      setToast({ type: 'err', text: 'Không có dữ liệu để xuất Excel.' });
      return;
    }
    const exportRows = filtered.map((r, idx) => ({
      STT: idx + 1,
      'Seal Number': r.seal_number,
      'Orders date': r.orders_date || '',
      'Received date': r.received_date || '',
      Status: r.status,
      'Released date': r.released_date || '',
      'Truck number': r.truck_number || '',
      'Seal type': r.seal_type || '',
      Invoice: r.invoice_no || '',
      Remark: r.remark || '',
    }));
    const ws = XLSX.utils.json_to_sheet(exportRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Seals');
    const today = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `Seal_Report_${today}.xlsx`);
    setToast({ type: 'ok', text: `Đã xuất ${exportRows.length} dòng ra file Seal_Report_${today}.xlsx.` });
  };

const toggleSelectAllSeals = () => {
    if (allFilteredSealsSelected) {
      const fSet = new Set(filtered.map((r) => r.seal_number));
      setSelectedSeals((prev) => prev.filter((s) => !fSet.has(s)));
    } else {
      const merged = new Set([...selectedSeals, ...filtered.map((r) => r.seal_number)]);
      setSelectedSeals(Array.from(merged));
    }
  };

  const toggleSelectSeal = (sealNo: string) => {
    setSelectedSeals((prev) =>
      prev.includes(sealNo) ? prev.filter((s) => s !== sealNo) : [...prev, sealNo]
    );
  };

  const getTransferTargets = () => {
    if (selectedSeals.length > 0) {
      return rows.filter((r) => r.status === 'In Stock' && selectedSeals.includes(r.seal_number));
    }
    return filtered.filter((r) => r.status === 'In Stock');
  };

  const openTransferModal = () => {
    const targets = getTransferTargets();
    if (targets.length === 0) {
      setToast({ type: 'err', text: 'Không có seal In Stock nào trong danh sách đang lọc để chuyển.' });
      return;
    }
    setTransferReason('Transferred to Factory 2');
    setShowTransferModal(true);
  };

  const handleConfirmTransfer = async () => {
    const targets = getTransferTargets().map((r) => r.seal_number);
    const reason = transferReason.trim();
    if (!reason) {
      setToast({ type: 'err', text: 'Vui lòng nhập lý do trước khi xác nhận Transfer.' });
      return;
    }
    setTransferring(true);
    setToast(null);
    const today = new Date().toISOString().slice(0, 10);
    const { error } = await supabase
      .from('seals')
      .update({
        status: 'Transferred',
        released_date: today,
        truck_number: null,
        remark: reason,
        source_module: 'manual',
        updated_at: new Date().toISOString(),
      })
      .in('seal_number', targets);

    if (error) {
      setToast({ type: 'err', text: `Lỗi cập nhật Transfer: ${error.message}` });
    } else {
      setShowTransferModal(false);
      setSelectedSeals([]);
      setToast({ type: 'ok', text: `Đã Transfer ${targets.length} mã seal. Lý do: ${reason}` });
      await loadSeals();
    }
    setTransferring(false);
  };

  const handleSyncExistingData = async () => {
    setSyncing(true);
    setToast(null);
    setSyncWarnings([]);
    const warnings: string[] = [];
    let updatedCount = 0;
    let warnCount = 0;
    try {
      const toDate10 = (v: any): string => {
        const s = String(v || '').trim();
        return s.length >= 10 ? s.slice(0, 10) : new Date().toISOString().slice(0, 10);
      };

      // 1. Quet EIR truoc (vi EIR thuong co day du so xe / trailer_no + ex_factory_date)
      const { data: eirs } = await supabase
        .from('equipment_reports')
        .select('invoice_no, trailer_no, equipment_no_seal, ex_factory_date');

      if (Array.isArray(eirs)) {
        for (const rep of eirs as any[]) {
          const parts = String(rep?.equipment_no_seal || '').split(' | ');
          const truck = (parts[0] || rep?.trailer_no || '').trim();
          const rawSeal = parts.slice(1).join(' | ').trim() || String(rep?.equipment_no_seal || '').trim();
          if (!rawSeal) continue;
          const res = await verifyAndConsumeSeals({
            rawSealInput: rawSeal,
            truckNumber: truck || null,
            releasedDate: toDate10(rep?.ex_factory_date),
            invoiceNo: String(rep?.invoice_no || '').trim() || null,
            sourceModule: 'eir',
            consume: true,
          });
          if (res.ok && res.foundSeals.length > 0) updatedCount += res.foundSeals.length;
          else if (!res.ok) { warnCount += 1; warnings.push(`[EIR] INV: ${rep?.invoice_no || "-"} | Seal: ${rawSeal} => ${res.message}`); }
        }
      }

      // 2. Quet Load Plan (dung dung key invoice_number, container_no, exit_factory_datetime)
      const { data: lp } = await supabase
        .from('load_plan_state')
        .select('rows')
        .eq('id', 'main')
        .maybeSingle();

      if (lp && Array.isArray((lp as any).rows)) {
        for (const r of (lp as any).rows) {
          const rawSeal = String(r?.seal_no || '').trim();
          if (!rawSeal) continue;
          const truck = String(r?.container_no || '').trim() || null;
          const relDate = toDate10(r?.exit_factory_datetime || r?.actual_ship_date || r?.vessel_etd);
          const inv = String(r?.invoice_number || '').trim() || null;

          // Neu seal da Used nhung dang trong truck_number thi cap nhat bu so xe
          const matches = rawSeal.toUpperCase().match(/WSV-[A-Z0-9]{5}/g) || [];
          if (matches.length > 0 && truck) {
            await supabase
              .from('seals')
              .update({ truck_number: truck, released_date: relDate, invoice_no: inv })
              .in('seal_number', matches)
              .is('truck_number', null);
          }

          const res = await verifyAndConsumeSeals({
            rawSealInput: rawSeal,
            truckNumber: truck,
            releasedDate: relDate,
            invoiceNo: inv,
            sourceModule: 'load_plan',
            consume: true,
          });
          if (res.ok && res.foundSeals.length > 0) updatedCount += res.foundSeals.length;
          else if (!res.ok) { warnCount += 1; warnings.push(`[Load Plan] INV: ${r?.invoice_number || "-"} | Seal: ${rawSeal} => ${res.message}`); }
        }
      }

      setSyncWarnings(warnings);
      setToast({
        type: 'ok',
        text: `Đã đồng bộ xong từ Load Plan & EIR (${updatedCount} lượt seal hợp lệ${warnCount > 0 ? `, ${warnCount} dòng cần kiểm tra lại` : ''}).`,
      });
      await loadSeals();
    } catch (err: any) {
      setToast({ type: 'err', text: `Lỗi đồng bộ: ${err?.message || err}` });
    }
    setSyncing(false);
  };

  const loadSeals = async () => {
    setLoading(true);
    const { data, error } = await supabase
      .from('seals')
      .select('*')
      .order('created_at', { ascending: false })
      .order('seal_number', { ascending: true });
    if (error) {
      setToast({ type: 'err', text: `Lỗi tải danh sách seal: ${error.message}` });
    } else {
      setRows((data || []) as SealRow[]);
    }
    setLoading(false);
  };

  useEffect(() => {
    loadSeals();
  }, []);

  const handleUploadExcel = async (file: File) => {
    setUploading(true);
    setToast(null);
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const json: any[] = XLSX.utils.sheet_to_json(ws, { defval: '' });

      const payload: any[] = [];
      for (const r of json) {
        const lowerMap: Record<string, any> = {};
        Object.keys(r).forEach((k) => {
          lowerMap[k.trim().toLowerCase()] = r[k];
        });

        const rawSeal = String(
          lowerMap['seal number'] ?? lowerMap['seal_number'] ?? lowerMap['seal no'] ?? ''
        )
          .trim()
          .toUpperCase();
        if (!rawSeal || !/^WSV-[A-Z0-9]{5}$/.test(rawSeal)) continue;

        const rawStatus = String(lowerMap['status'] ?? 'In Stock').trim().toLowerCase();
        const status: 'In Stock' | 'Used' | 'Transferred' = rawStatus.includes('transfer') ? 'Transferred' : rawStatus.includes('used') ? 'Used' : 'In Stock';

        const truck = String(lowerMap['truck number'] ?? lowerMap['truck_number'] ?? '').trim();
        const remark = String(lowerMap['remark'] ?? '').trim();

        payload.push({
          seal_number: rawSeal,
          orders_date: parseExcelDate(lowerMap['orders date'] ?? lowerMap['order date'] ?? lowerMap['orders_date']),
          received_date: parseExcelDate(lowerMap['received date'] ?? lowerMap['received_date']),
          status,
          released_date: parseExcelDate(
            lowerMap['relased date'] ?? lowerMap['released date'] ?? lowerMap['released_date']
          ),
          truck_number: truck && truck !== '-' ? truck : null,
          seal_type: String(lowerMap['seal type'] ?? lowerMap['seal_type'] ?? 'Bolt seal').trim() || 'Bolt seal',
          remark: remark && remark !== '-' ? remark : null,
        });
      }

      if (payload.length === 0) {
        setToast({
          type: 'err',
          text: 'Không tìm thấy mã seal hợp lệ (định dạng WSV-XXXXX) trong file Excel.',
        });
        setUploading(false);
        return;
      }

      const { error } = await supabase
        .from('seals')
        .upsert(payload, { onConflict: 'seal_number', ignoreDuplicates: true });

      if (error) {
        setToast({ type: 'err', text: `Lỗi upload: ${error.message}` });
      } else {
        setToast({ type: 'ok', text: `Đã xử lý ${payload.length} mã seal từ file "${file.name}".` });
        await loadSeals();
      }
    } catch (err: any) {
      setToast({ type: 'err', text: `Không đọc được file: ${err?.message || err}` });
    }
    setUploading(false);
  };

  const sealTypes = useMemo(() => {
    const s = new Set<string>();
    rows.forEach((r) => s.add(r.seal_type || 'Bolt seal'));
    return Array.from(s).sort();
  }, [rows]);

  const statsByType = useMemo(() => {
    const map = new Map<string, { total: number; used: number; transferred: number; inStock: number }>();
    rows.forEach((r) => {
      const t = r.seal_type || 'Bolt seal';
      const cur = map.get(t) || { total: 0, used: 0, transferred: 0, inStock: 0 };
      cur.total += 1;
      if (r.status === 'Used') cur.used += 1;
      else if (r.status === 'Transferred') cur.transferred += 1;
      else cur.inStock += 1;
      map.set(t, cur);
    });
    return Array.from(map.entries()).map(([type, v]) => ({ type, ...v }));
  }, [rows]);

  const totals = useMemo(() => {
    const used = rows.filter((r) => r.status === 'Used').length;
    const transferred = rows.filter((r) => r.status === 'Transferred').length;
    return { total: rows.length, used, transferred, inStock: rows.length - used - transferred };
  }, [rows]);

  const filtered = useMemo(() => {
    const tokens = search
      .toLowerCase()
      .split(/[\s,;/|]+/)
      .map((t) => t.trim())
      .filter(Boolean);
    return rows.filter((r) => {
      if (statusFilter !== 'ALL' && r.status !== statusFilter) return false;
      if (typeFilter !== 'ALL' && r.seal_type !== typeFilter) return false;
      if (tokens.length === 0) return true;
      const seal = r.seal_number.toLowerCase();
      const truck = (r.truck_number || '').toLowerCase();
      const inv = (r.invoice_no || '').toLowerCase();
      const remark = (r.remark || '').toLowerCase();
      return tokens.some(
        (t) => seal.includes(t) || truck.includes(t) || inv.includes(t) || remark.includes(t)
      );
    }).sort((a, b) => {
      const aHasInfo = Boolean((a.truck_number || '').trim() && (a.invoice_no || '').trim());
      const bHasInfo = Boolean((b.truck_number || '').trim() && (b.invoice_no || '').trim());

      // 1. Seal da co so xe & so invoice len tren cung
      if (aHasInfo !== bHasInfo) return aHasInfo ? -1 : 1;

      // 2. Trong nhom da co so xe & invoice -> sort theo invoice_no giam dan
      if (aHasInfo && bHasInfo) {
        const invCmp = String(b.invoice_no || '').localeCompare(String(a.invoice_no || ''), undefined, {
          numeric: true,
          sensitivity: 'base',
        });
        if (invCmp !== 0) return invCmp;
        return a.seal_number.localeCompare(b.seal_number, undefined, { numeric: true, sensitivity: 'base' });
      }

      // 3. Nhom chua release -> Cable seal o tren, Bolt seal o duoi
      const typeRank = (t: string) => {
        const s = (t || '').toLowerCase();
        if (s.includes('cable')) return 0;
        if (s.includes('bolt')) return 1;
        return 2;
      };
      const rankDiff = typeRank(a.seal_type) - typeRank(b.seal_type);
      if (rankDiff !== 0) return rankDiff;

      return a.seal_number.localeCompare(b.seal_number, undefined, { numeric: true, sensitivity: 'base' });
    });
  }, [rows, search, statusFilter, typeFilter]);


  const allFilteredSealsSelected =
    filtered.length > 0 && filtered.every((r) => selectedSeals.includes(r.seal_number));

  return (
    <div className="h-screen bg-slate-50 p-4 md:p-5 flex flex-col overflow-hidden">
      <div className="max-w-7xl w-full mx-auto flex flex-col gap-4 flex-1 min-h-0">
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-blue-600 text-white flex items-center justify-center">
              <ShieldCheck className="w-5 h-5" />
            </div>
            <div>
              <h1 className="text-lg font-bold text-slate-900">Seal Verification</h1>
              <p className="text-xs text-slate-500">
                Quản lý tồn kho, upload danh sách seal (WSV-XXXXX) và đối chiếu tự động từ Load Plan / EIR
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={syncing}
              onClick={handleSyncExistingData}
              className="px-3 py-2 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-800 text-xs font-semibold inline-flex items-center gap-1.5 disabled:opacity-60"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${syncing ? 'animate-spin' : ''}`} />
              {syncing ? 'Đang đồng bộ...' : 'Đồng bộ Load Plan / EIR'}
            </button>
            <button
              type="button"
              onClick={loadSeals}
              className="px-3 py-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-xs font-medium inline-flex items-center gap-1.5"
            >
              <RefreshCw className="w-3.5 h-3.5" /> Làm mới
            </button>
            <button
              type="button"
              onClick={handleExportExcel}
              className="px-3 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold inline-flex items-center gap-1.5"
            >
              <Download className="w-3.5 h-3.5" /> Xuất Excel
            </button>
            <input
              ref={fileRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) handleUploadExcel(f);
                e.target.value = '';
              }}
            />
            <button
              type="button"
              disabled={uploading}
              onClick={() => fileRef.current?.click()}
              className="px-4 py-2 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 disabled:opacity-60"
            >
              <Upload className="w-3.5 h-3.5" />
              {uploading ? 'Đang tải lên...' : 'Upload danh sách Seal (Excel)'}
            </button>
          </div>
        </div>

                <div className="inline-flex rounded-lg bg-slate-200/70 p-1">
          <button
            type="button"
            onClick={() => setActiveTab('tracking')}
            className={`px-4 py-1.5 rounded-md text-xs font-semibold transition ${
              activeTab === 'tracking'
                ? 'bg-blue-600 text-white shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Theo dõi Seal
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('generator')}
            className={`px-4 py-1.5 rounded-md text-xs font-semibold transition ${
              activeTab === 'generator'
                ? 'bg-blue-600 text-white shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Tạo số Seal
          </button>
        </div>

        {activeTab === 'generator' ? (
          <SealGeneratorTab onStockTransferred={loadSeals} />
        ) : (
        <>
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
        {syncWarnings.length > 0 && (
          <div className="px-4 py-2.5 rounded-lg text-xs border bg-amber-50 border-amber-200 text-amber-900 max-h-32 overflow-auto space-y-1">
            <div className="font-semibold">Chi tiết các dòng cần kiểm tra lại ({syncWarnings.length}):</div>
            {syncWarnings.map((w, i) => (
              <div key={i} className="font-mono text-[11px]">{i + 1}. {w}</div>
            ))}
          </div>
        )}

        {/* Dashboard tong quan */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex items-center justify-between">
            <div>
              <div className="text-xs text-slate-500">Tổng lượng Seal</div>
              <div className="text-2xl font-bold text-slate-900 mt-1">{totals.total}</div>
            </div>
            <Package className="w-8 h-8 text-blue-600 opacity-80" />
          </div>
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex items-center justify-between">
            <div>
              <div className="text-xs text-slate-500">Đã sử dụng (Used)</div>
              <div className="text-2xl font-bold text-amber-600 mt-1">{totals.used}</div>
            </div>
            <AlertTriangle className="w-8 h-8 text-amber-500 opacity-80" />
          </div>
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex items-center justify-between">
            <div>
              <div className="text-xs text-slate-500">Đã chuyển (Transferred)</div>
              <div className="text-2xl font-bold text-indigo-600 mt-1">{totals.transferred}</div>
            </div>
            <Package className="w-8 h-8 text-indigo-500 opacity-80" />
          </div>
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm flex items-center justify-between">
            <div>
              <div className="text-xs text-slate-500">Tồn kho (In Stock)</div>
              <div className="text-2xl font-bold text-emerald-600 mt-1">{totals.inStock}</div>
            </div>
            <CheckCircle2 className="w-8 h-8 text-emerald-600 opacity-80" />
          </div>
        </div>

        {/* Thong ke theo tung loai (Seal type) */}
        {statsByType.length > 0 && (
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <h2 className="text-xs font-bold text-slate-700 uppercase tracking-wide mb-3">
              Thống kê theo từng loại (Seal Type)
            </h2>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
              {statsByType.map((s) => (
                <div key={s.type} className="border border-slate-200 rounded-lg p-3 bg-slate-50">
                  <div className="text-xs font-bold text-slate-800">{s.type}</div>
                  <div className="mt-2 flex items-center justify-between text-[11px] text-slate-600">
                    <span>Tổng: <strong className="text-slate-900">{s.total}</strong></span>
                    <span>Đã dùng: <strong className="text-amber-600">{s.used}</strong></span>
                    <span>Transfer: <strong className="text-indigo-600">{s.transferred}</strong></span>
                    <span>Tồn: <strong className="text-emerald-600">{s.inStock}</strong></span>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Bo loc & bang danh sach */}
        <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden flex flex-col flex-1 min-h-0">
          <div className="p-4 border-b border-slate-200 flex flex-wrap items-center gap-2">
            <div className="relative flex-1 min-w-[220px]">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Tìm hoặc dán nhiều số seal, số xe, invoice (cách nhau bằng dấu cách, phẩy, xuống dòng)..."
                className="w-full pl-9 pr-8 py-2 text-xs border border-slate-300 rounded-lg"
              />
              {search && (
                <button
                  type="button"
                  onClick={() => setSearch('')}
                  title="Xóa tìm kiếm"
                  className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                >
                  <X className="w-4 h-4" />
                </button>
              )}
            </div>
            <select
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value as any)}
              className="px-3 py-2 text-xs border border-slate-300 rounded-lg bg-white"
            >
              <option value="ALL">Tất cả trạng thái</option>
              <option value="In Stock">In Stock</option>
              <option value="Used">Used</option>
              <option value="Transferred">Transferred</option>
            </select>
            <select
              value={typeFilter}
              onChange={(e) => setTypeFilter(e.target.value)}
              className="px-3 py-2 text-xs border border-slate-300 rounded-lg bg-white"
            >
              <option value="ALL">Tất cả loại seal</option>
              {sealTypes.map((t) => (
                <option key={t} value={t}>{t}</option>
              ))}
            </select>
            {(selectedSeals.length > 0 || search.trim().length > 0) && getTransferTargets().length > 0 && (
              <button
                type="button"
                disabled={transferring}
                onClick={openTransferModal}
                className="px-3 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold disabled:opacity-60"
              >
                {transferring
                  ? 'Đang chuyển...'
                  : `Transfer (${getTransferTargets().length})`}
              </button>
            )}
          </div>

          <div className="overflow-auto flex-1">
            <table className="w-full text-xs border-collapse">
              <thead className="bg-slate-100 text-slate-700 sticky top-0 z-10">
                <tr>
                  <th className="p-2.5 text-left border-b">STT</th>
                  <th className="p-2.5 text-left border-b">Seal Number</th>
                  <th className="p-2.5 text-left border-b">Orders date</th>
                  <th className="p-2.5 text-left border-b">Received date</th>
                  <th className="p-2.5 text-left border-b">Status</th>
                  <th className="p-2.5 text-left border-b">Released date</th>
                  <th className="p-2.5 text-left border-b">Truck number</th>
                  <th className="p-2.5 text-left border-b">Seal type</th>
                  <th className="p-2.5 text-left border-b">Remark</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {loading ? (
                  <tr>
                    <td colSpan={10} className="p-6 text-center text-slate-500">Đang tải dữ liệu...</td>
                  </tr>
                ) : filtered.length === 0 ? (
                  <tr>
                    <td colSpan={10} className="p-6 text-center text-slate-400 italic">
                      Chưa có dữ liệu seal. Bấm "Upload danh sách Seal (Excel)" để nạp file.
                    </td>
                  </tr>
                ) : (
                  filtered.map((r, idx) => (
                    <tr key={r.id} className="hover:bg-slate-50">
                      <td className="p-2.5 text-slate-500">{idx + 1}</td>
                      <td className="p-2.5 font-mono font-semibold text-slate-900">{r.seal_number}</td>
                      <td className="p-2.5 text-slate-600">{r.orders_date || '-'}</td>
                      <td className="p-2.5 text-slate-600">{r.received_date || '-'}</td>
                      <td className="p-2.5">
                        <span
                          className={`px-2 py-0.5 rounded-full text-[11px] font-semibold ${
                            r.status === 'In Stock'
                              ? 'bg-emerald-100 text-emerald-700'
                              : r.status === 'Transferred'
                              ? 'bg-indigo-100 text-indigo-700'
                              : 'bg-amber-100 text-amber-700'
                          }`}
                        >
                          {r.status}
                        </span>
                      </td>
                      <td className="p-2.5 text-slate-600">{r.released_date || '-'}</td>
                      <td className="p-2.5 font-medium text-slate-800">{r.truck_number || '-'}</td>
                      <td className="p-2.5 text-slate-600">{r.seal_type}</td>
                      <td className="p-2.5 text-slate-500">{r.remark || r.invoice_no || '-'}</td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
        </>
        )}
      </div>
      {showTransferModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-[1px] flex items-center justify-center p-4">
          <div className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-md overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-bold text-slate-900">
                Xác nhận Transfer ({getTransferTargets().length} seal)
              </h3>
              <button
                type="button"
                onClick={() => setShowTransferModal(false)}
                className="text-slate-400 hover:text-slate-700"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-5 space-y-3">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1.5">
                  Lý do Transfer (bắt buộc) <span className="text-rose-500">*</span>
                </label>
                <textarea
                  rows={3}
                  autoFocus
                  value={transferReason}
                  onChange={(e) => setTransferReason(e.target.value)}
                  placeholder="Nhập lý do chuyển seal (vd: Transferred to Factory 2, Hỏng seal, Xuất mẫu...)"
                  className="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-indigo-500"
                />
              </div>
              <div className="flex flex-wrap gap-1.5">
                {['Transferred to Factory 2', 'Hỏng seal', 'Xuất mẫu'].map((preset) => (
                  <button
                    key={preset}
                    type="button"
                    onClick={() => setTransferReason(preset)}
                    className="px-2.5 py-1 rounded-md text-[11px] bg-slate-100 hover:bg-slate-200 text-slate-700"
                  >
                    {preset}
                  </button>
                ))}
              </div>
            </div>
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowTransferModal(false)}
                className="px-3.5 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-medium text-slate-700"
              >
                Hủy
              </button>
              <button
                type="button"
                disabled={transferring || !transferReason.trim()}
                onClick={handleConfirmTransfer}
                className="px-4 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold disabled:opacity-50"
              >
                {transferring ? 'Đang xử lý...' : 'Xác nhận Transfer'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}