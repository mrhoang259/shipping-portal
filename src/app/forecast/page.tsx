'use client';

import React, { useEffect, useMemo, useRef, useState } from 'react';
import Link from 'next/link';
import * as XLSX from 'xlsx';
import { supabase } from '@/lib/supabase';
import { useAuth } from '@/components/AuthProvider';

type ForecastRecord = {
  id?: string;
  buyer_name: string;
  style_name: string;
  est_unit_price: number;
  month_key: string;
  forecast_qty: number;
  note?: string | null;
};

type MatrixRow = {
  key: string; // buyer||style_name
  buyer_name: string;
  style_name: string; // MODEL | ITEM | COLOR
  model: string;
  item: string;
  color: string;
  est_unit_price: number;
  months: Record<string, number>; // 'YYYY-MM' -> qty
};

const MONTHS = ['01', '02', '03', '04', '05', '06', '07', '08', '09', '10', '11', '12'];
const MONTH_LABELS = ['JAN', 'FEB', 'MAR', 'APRIL', 'MAY', 'JUNE', 'JULY', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];

function fmtNum(n: number) {
  return n === 0 ? '-' : Math.round(n).toLocaleString('en-US');
}

function splitStyleParts(styleName: string): { model: string; item: string; color: string } {
  const parts = String(styleName || '').split('|').map((s) => s.trim());
  if (parts.length >= 3) {
    return {
      model: parts[0],
      item: parts[1],
      color: parts.slice(2).join(' | '),
    };
  }
  if (parts.length === 2) {
    return { model: parts[0], item: parts[1], color: '' };
  }
  return { model: styleName, item: '', color: '' };
}

function getModelGroupKey(model: string): string {
  return model.replace(/\s+(Men|Women)$/i, '').trim();
}

function sortRows(list: MatrixRow[]): MatrixRow[] {
  return [...list].sort((a, b) => {
    if (a.buyer_name !== b.buyer_name) {
      if (a.buyer_name === 'ON') return -1;
      if (b.buyer_name === 'ON') return 1;
      return a.buyer_name.localeCompare(b.buyer_name);
    }
    const gA = getModelGroupKey(a.model);
    const gB = getModelGroupKey(b.model);
    if (gA !== gB) return gA.localeCompare(gB);
    if (a.model !== b.model) return a.model.localeCompare(b.model);
    return a.item.localeCompare(b.item);
  });
}

export default function ForecastPage() {
  const { loading: authLoading, isAdmin, hasPermission } = useAuth();
  const canView = isAdmin || hasPermission('forecast', 'view');
  const canCreate = isAdmin || hasPermission('forecast', 'create');
  const canEdit = isAdmin || hasPermission('forecast', 'edit');
  const canDelete = isAdmin || hasPermission('forecast', 'delete');
  const canExport = isAdmin || hasPermission('forecast', 'export');
  const AVAILABLE_YEARS = ['2026', '2027', '2028'];
  const [selectedYears, setSelectedYears] = useState<string[]>(['2027']);
  const year = selectedYears[0] || '2027';
  const saveSelectedYearsPref = (next: string[]) => {
    const PREF_KEY = 'order_forecast_selected_years';
    try {
      localStorage.setItem(PREF_KEY, JSON.stringify(next));
    } catch {
      // ignore localStorage error
    }
    (async () => {
      try {
        const { data: { user } } = await supabase.auth.getUser();
        if (!user) return;
        const { error } = await supabase.from('user_preferences').upsert(
          {
            user_id: user.id,
            pref_key: PREF_KEY,
            pref_value: next,
            updated_at: new Date().toISOString(),
          },
          { onConflict: 'user_id,pref_key' }
        );
        if (error) {
          console.error('[Forecast] Save years pref error:', error.message);
        }
      } catch (e) {
        console.error('[Forecast] Save years pref failed:', e);
      }
    })();
  };

  // Tải các năm đã tick từ localStorage (tức thì) và Supabase (đồng bộ đa thiết bị)
  useEffect(() => {
    let cancelled = false;
    const PREF_KEY = 'order_forecast_selected_years';
    try {
      const cached = localStorage.getItem(PREF_KEY);
      if (cached !== null) {
        const parsed = JSON.parse(cached);
        if (Array.isArray(parsed) && parsed.length > 0) {
          setSelectedYears(parsed as string[]);
        }
      }
    } catch {
      // ignore localStorage error
    }
    (async () => {
      try {
        const { data: { user } } = await supabase.auth.getUser();
        if (!user || cancelled) return;
        const { data, error } = await supabase
          .from('user_preferences')
          .select('pref_value')
          .eq('user_id', user.id)
          .eq('pref_key', PREF_KEY)
          .maybeSingle();
        if (error) {
          console.error('[Forecast] Load years pref error:', error.message);
          return;
        }
        if (!cancelled && data && Array.isArray(data.pref_value) && data.pref_value.length > 0) {
          const next = data.pref_value as string[];
          setSelectedYears(next);
          try {
            localStorage.setItem(PREF_KEY, JSON.stringify(next));
          } catch {
            // ignore
          }
        }
      } catch (e) {
        console.error('[Forecast] Load years pref failed:', e);
      }
    })();
    return () => { cancelled = true; };
  }, []);

  const setYear = (y: string) => {
    const next = [y];
    setSelectedYears(next);
    saveSelectedYearsPref(next);
  };
  const toggleYear = (y: string) => {
    const next = selectedYears.includes(y)
      ? (selectedYears.length === 1 ? selectedYears : selectedYears.filter((item) => item !== y))
      : [...selectedYears, y].sort();
    setSelectedYears(next);
    saveSelectedYearsPref(next);
  };
  const [buyerFilter, setBuyerFilter] = useState<string>('ALL');
  const [rows, setRows] = useState<MatrixRow[]>([]);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [msg, setMsg] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Checkbox & Bulk Edit
  const [selectedKeys, setSelectedKeys] = useState<Set<string>>(new Set());
  const [showBulkEdit, setShowBulkEdit] = useState(false);
  const [bulkBuyer, setBulkBuyer] = useState('');
  const [bulkModel, setBulkModel] = useState('');
  const [bulkItem, setBulkItem] = useState('');
  const [bulkColor, setBulkColor] = useState('');

  // Delete reason modal
  const [showDeleteModal, setShowDeleteModal] = useState(false);
  const [deleteReason, setDeleteReason] = useState('');

  // Add row modal
  const [showAddModal, setShowAddModal] = useState(false);
  const [newBuyer, setNewBuyer] = useState('ON');
  const [newModel, setNewModel] = useState('');
  const [newItem, setNewItem] = useState('');
  const [newColor, setNewColor] = useState('');
  const [editingRowKey, setEditingRowKey] = useState<string | null>(null);
  const [inlineEditKey, setInlineEditKey] = useState<string | null>(null);
  const [inlineModelVal, setInlineModelVal] = useState('');

  const [activeTab, setActiveTab] = useState<'forecast' | 'price'>('forecast');
  // Estimated Price input theo Model (vd: 'ON||Cloudmonster 3 Hyper LS' -> '32.5')
  const [modelPriceInputs, setModelPriceInputs] = useState<Record<string, string>>({});
  // Import preview modal (co doi chieu New / Changed / Same theo key BUYER/MODEL/ITEM/COLOR)
  const [importPreview, setImportPreview] = useState<{
    fileName: string;
    detectedYear: string;
    monthCount: number;
    totalQty: number;
    rows: MatrixRow[];
    diffItems: Array<{
      key: string;
      status: 'NEW' | 'CHANGED' | 'SAME';
      buyer_name: string;
      model: string;
      item: string;
      color: string;
      oldTotal: number;
      newTotal: number;
      changes: Array<{ monthKey: string; oldQty: number; newQty: number }>;
    }>;
    newCount: number;
    changedCount: number;
    sameCount: number;
  } | null>(null);

  const monthKeys = useMemo(() => MONTHS.map((m) => `${year}-${m}`), [year]);

  const loadData = async (targetYears: string | string[]) => {
    const yrs = Array.isArray(targetYears) ? targetYears : [targetYears];
    const keys = yrs.flatMap((y) => MONTHS.map((m) => `${y}-${m}`));
    setLoading(true);
    setMsg(null);
    const { data, error } = await supabase
      .from('style_forecasts')
      .select('*')
      .in('month_key', keys);

    if (error) {
      setMsg({ type: 'err', text: `Lỗi tải dữ liệu: ${error.message}` });
      setRows([]);
      setLoading(false);
      return;
    }

    const map = new Map<string, MatrixRow>();
    for (const r of (data || []) as ForecastRecord[]) {
      const b = String(r.buyer_name || '').trim().toUpperCase();
      const s = String(r.style_name || '').trim();
      if (!b || !s) continue;
      const k = `${b}||${s}`;
      const { model, item, color } = splitStyleParts(s);
      const existing = map.get(k) || {
        key: k,
        buyer_name: b,
        style_name: s,
        model,
        item,
        color,
        est_unit_price: Number(r.est_unit_price) || 0,
        months: {},
      };
      if (Number(r.est_unit_price) > 0) existing.est_unit_price = Number(r.est_unit_price);
      existing.months[r.month_key] = Number(r.forecast_qty) || 0;
      map.set(k, existing);
    }

    const activeRows = Array.from(map.values()).filter((r) =>
      Object.values(r.months).some((q) => q > 0)
    );
    setRows(sortRows(activeRows));
    setLoading(false);
  };

  useEffect(() => {
    loadData(selectedYears);
  }, [selectedYears]);

  const upsertRowsToDb = async (targetRows: MatrixRow[], targetMonthKeys: string[] = monthKeys) => {
    if (!canCreate && !canEdit) return { message: 'Không có quyền ghi dữ liệu Orders Forecast.' } as any;
    const payload: ForecastRecord[] = [];
    for (const r of targetRows) {
      for (const mk of targetMonthKeys) {
        const q = r.months[mk] || 0;
        payload.push({
          buyer_name: r.buyer_name,
          style_name: r.style_name,
          est_unit_price: r.est_unit_price || 0,
          month_key: mk,
          forecast_qty: q,
        });
      }
    }
    if (payload.length === 0) return null;
    const { error } = await supabase
      .from('style_forecasts')
      .upsert(payload, { onConflict: 'buyer_name,style_name,month_key' });
    return error;
  };

  const parseForecastMonth = (rawHeader: unknown, fallbackYear: string): string | null => {
    const s = String(rawHeader || '')
      .toUpperCase()
      .replace(/\s+/g, '')
      .replace(/[-_\/\.]/g, '');
    if (!s) return null;
    const monthMap: Record<string, string> = {
      JAN: '01', JANUARY: '01',
      FEB: '02', FEBRUARY: '02',
      MAR: '03', MARCH: '03',
      APR: '04', APRIL: '04',
      MAY: '05',
      JUN: '06', JUNE: '06',
      JUL: '07', JULY: '07',
      AUG: '08', AUGUST: '08',
      SEP: '09', SEPT: '09', SEPTEMBER: '09',
      OCT: '10', OCTOBER: '10',
      NOV: '11', NOVEMBER: '11',
      DEC: '12', DECEMBER: '12',
    };
    const m = s.match(/^([A-Z]+)(\d{2,4})?$/);
    if (!m) return null;
    const mm = monthMap[m[1]];
    if (!mm) return null;
    let yy = m[2] || fallbackYear;
    if (yy.length === 2) yy = '20' + yy;
    return `${yy}-${mm}`;
  };

  // Doc file Excel ho tro nhieu bang/nam trong cung 1 sheet (vd: 2026 dung BRAND + COLOR | Exgo, 2027 dung BUYER + COLOR)
  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!canCreate) { setMsg({ type: 'err', text: 'Bạn không có quyền import file Orders Forecast.' }); e.target.value = ''; return; }
    const file = e.target.files?.[0];
    if (!file) return;
    setMsg(null);

    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const grid = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });

      // Tim tat ca cac dong header (chua BUYER hoac BRAND + MODEL/ITEM/COLOR)
      const sections: Array<{
        headerIdx: number;
        buyerCol: number;
        modelCol: number;
        itemCol: number;
        colorCol: number;
        monthCols: Array<{ colIdx: number; monthKey: string }>;
        sectionYear: string;
      }> = [];

      for (let i = 0; i < grid.length; i++) {
        const headers = (grid[i] || []).map((c) => String(c || '').trim().toUpperCase());
        const buyerCol = headers.findIndex((h) => h === 'BUYER' || h === 'BRAND');
        const modelCol = headers.findIndex((h) => h === 'MODEL');
        const itemCol = headers.findIndex((h) => h === 'ITEM');
        const colorCol = headers.findIndex((h) => h.startsWith('COLOR'));

        if (buyerCol >= 0 && (modelCol >= 0 || itemCol >= 0 || colorCol >= 0)) {
          const monthCols: Array<{ colIdx: number; monthKey: string }> = [];
          let sectionYear = year;
          headers.forEach((h, idx) => {
            if (h === 'TOTAL' || h === 'GRAND TOTAL') return;
            const mk = parseForecastMonth(h, year);
            if (mk) {
              monthCols.push({ colIdx: idx, monthKey: mk });
              sectionYear = mk.slice(0, 4);
            }
          });
          if (monthCols.length > 0) {
            sections.push({ headerIdx: i, buyerCol, modelCol, itemCol, colorCol, monthCols, sectionYear });
          }
        }
      }

      if (sections.length === 0) {
        setMsg({ type: 'err', text: 'Không tìm thấy dòng tiêu đề (BUYER/BRAND, MODEL, ITEM, COLOR) trong file Excel.' });
        return;
      }

      const importedMap = new Map<string, MatrixRow>();
      const yearsSet = new Set<string>();
      let totalQty = 0;
      let totalMonthCols = 0;

      for (let sIdx = 0; sIdx < sections.length; sIdx++) {
        const sec = sections[sIdx];
        const nextHeaderIdx = sIdx + 1 < sections.length ? sections[sIdx + 1].headerIdx : grid.length;
        yearsSet.add(sec.sectionYear);
        totalMonthCols = Math.max(totalMonthCols, sec.monthCols.length);

        let lastBuyer = '';
        for (let r = sec.headerIdx + 1; r < nextHeaderIdx; r++) {
          const row = grid[r] || [];
          const rawBuyer = sec.buyerCol >= 0 ? String(row[sec.buyerCol] || '').trim().toUpperCase() : '';
          const model = sec.modelCol >= 0 ? String(row[sec.modelCol] || '').trim() : '';
          const item = sec.itemCol >= 0 ? String(row[sec.itemCol] || '').trim() : '';
          const color = sec.colorCol >= 0 ? String(row[sec.colorCol] || '').trim() : '';

          const joinedCheck = `${rawBuyer} ${model} ${item} ${color}`.toUpperCase();
          // Bo qua dong tieu de nam (WSV ORDER FORECAST ...), dong trong, dong Total
          if (!model && !item && !color) continue;
          if (
            joinedCheck.includes('WSV ORDER FORECAST') ||
            joinedCheck.includes('GRAND TOTAL') ||
            joinedCheck.includes('ON TOTAL') ||
            joinedCheck.includes('ASP TOTAL') ||
            model.toUpperCase().startsWith('TOTAL ') ||
            rawBuyer.endsWith(' TOTAL')
          ) {
            continue;
          }

          if (rawBuyer) lastBuyer = rawBuyer;
          const buyer = rawBuyer || lastBuyer || 'ON';
          const styleName = [model, item, color].filter(Boolean).join(' | ');
          if (!styleName) continue;

          const key = `${buyer}||${styleName}`;
          const existing: MatrixRow = importedMap.get(key) || {
            key,
            buyer_name: buyer,
            style_name: styleName,
            model,
            item,
            color,
            est_unit_price: 0,
            months: {},
          };

          for (const mc of sec.monthCols) {
            const rawVal = row[mc.colIdx];
            const cleaned = String(rawVal ?? '').replace(/,/g, '').replace(/-/g, '').trim();
            const num = parseInt(cleaned || '0', 10);
            if (!Number.isNaN(num) && num > 0) {
              existing.months[mc.monthKey] = (existing.months[mc.monthKey] || 0) + num;
              totalQty += num;
            }
          }

          importedMap.set(key, existing);
        }
      }

      const detectedYears = Array.from(yearsSet).sort();
      const allMonthKeys = detectedYears.flatMap((y) => MONTHS.map((m) => `${y}-${m}`));
      const primaryYear = yearsSet.has(year) ? year : detectedYears[0];

      // Tai du lieu cu cua tat ca cac nam co trong file de doi chieu chinh xac
      const { data: existingDbData } = await supabase
        .from('style_forecasts')
        .select('*')
        .in('month_key', allMonthKeys);

      const existingByKey = new Map<string, MatrixRow>();
      const priceByKey = new Map<string, number>();
      for (const r of (existingDbData || []) as ForecastRecord[]) {
        const b = String(r.buyer_name || '').trim().toUpperCase();
        const s = String(r.style_name || '').trim();
        if (!b || !s) continue;
        const k = `${b}||${s}`;
        const { model, item, color } = splitStyleParts(s);
        const ex = existingByKey.get(k) || {
          key: k,
          buyer_name: b,
          style_name: s,
          model,
          item,
          color,
          est_unit_price: 0,
          months: {},
        };
        if (Number(r.est_unit_price) > 0) {
          ex.est_unit_price = Number(r.est_unit_price);
          priceByKey.set(k, Number(r.est_unit_price));
        }
        ex.months[r.month_key] = Number(r.forecast_qty) || 0;
        existingByKey.set(k, ex);
      }

      const importedRows = Array.from(importedMap.values()).map((imp) => ({
        ...imp,
        est_unit_price: priceByKey.get(imp.key) || imp.est_unit_price || 0,
      }));

      const diffItems: Array<{
        key: string;
        status: 'NEW' | 'CHANGED' | 'SAME';
        buyer_name: string;
        model: string;
        item: string;
        color: string;
        oldTotal: number;
        newTotal: number;
        changes: Array<{ monthKey: string; oldQty: number; newQty: number }>;
      }> = [];

      let newCount = 0;
      let changedCount = 0;
      let sameCount = 0;

      for (const imp of importedRows) {
        const oldRow = existingByKey.get(imp.key);
        const newTotal = allMonthKeys.reduce((s, mk) => s + (imp.months[mk] || 0), 0);

        if (!oldRow) {
          newCount++;
          const changes = allMonthKeys
            .filter((mk) => (imp.months[mk] || 0) > 0)
            .map((mk) => ({ monthKey: mk, oldQty: 0, newQty: imp.months[mk] || 0 }));
          diffItems.push({
            key: imp.key,
            status: 'NEW',
            buyer_name: imp.buyer_name,
            model: imp.model,
            item: imp.item,
            color: imp.color,
            oldTotal: 0,
            newTotal,
            changes,
          });
        } else {
          const oldTotal = allMonthKeys.reduce((s, mk) => s + (oldRow.months[mk] || 0), 0);
          const changes: Array<{ monthKey: string; oldQty: number; newQty: number }> = [];
          for (const mk of allMonthKeys) {
            const oq = oldRow.months[mk] || 0;
            const nq = imp.months[mk] || 0;
            if (oq !== nq) changes.push({ monthKey: mk, oldQty: oq, newQty: nq });
          }
          if (changes.length > 0) {
            changedCount++;
            diffItems.push({
              key: imp.key,
              status: 'CHANGED',
              buyer_name: imp.buyer_name,
              model: imp.model,
              item: imp.item,
              color: imp.color,
              oldTotal,
              newTotal,
              changes,
            });
          } else {
            sameCount++;
            diffItems.push({
              key: imp.key,
              status: 'SAME',
              buyer_name: imp.buyer_name,
              model: imp.model,
              item: imp.item,
              color: imp.color,
              oldTotal,
              newTotal,
              changes: [],
            });
          }
        }
      }

      const statusOrder = { NEW: 0, CHANGED: 1, SAME: 2 };
      diffItems.sort((a, b) => {
        if (statusOrder[a.status] !== statusOrder[b.status]) {
          return statusOrder[a.status] - statusOrder[b.status];
        }
        return a.key.localeCompare(b.key);
      });

      setImportPreview({
        fileName: file.name,
        detectedYear: detectedYears.join(', '),
        monthCount: totalMonthCols,
        totalQty,
        rows: importedRows,
        diffItems,
        newCount,
        changedCount,
        sameCount,
      });
      void primaryYear;
    } catch (err) {
      setMsg({ type: 'err', text: `Lỗi đọc file Excel: ${err instanceof Error ? err.message : String(err)}` });
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const confirmImport = async () => {
    if (!canCreate) { setMsg({ type: 'err', text: 'Bạn không có quyền lưu dữ liệu import Orders Forecast.' }); return; }
    if (!importPreview) return;
    setSaving(true);
    setMsg(null);
    const years = importPreview.detectedYear.split(',').map((y) => y.trim()).filter(Boolean);
    const allMonthKeys = years.flatMap((y) => MONTHS.map((m) => `${y}-${m}`));
    const payload: ForecastRecord[] = [];
    for (const r of importPreview.rows) {
      for (const mk of allMonthKeys) {
        const q = r.months[mk] || 0;
        if (q > 0) {
          payload.push({
            buyer_name: r.buyer_name,
            style_name: r.style_name,
            est_unit_price: r.est_unit_price || 0,
            month_key: mk,
            forecast_qty: q,
          });
        }
      }
    }
    const { error: err } =
      payload.length > 0
        ? await supabase
            .from('style_forecasts')
            .upsert(payload, { onConflict: 'buyer_name,style_name,month_key' })
        : { error: null };
    setSaving(false);

    if (err) {
      setMsg({ type: 'err', text: `Lỗi lưu dữ liệu import: ${err.message}` });
      return;
    }

    await loadData(year);
    setMsg({
      type: 'ok',
      text: `Đã lưu ${importPreview.rows.length} dòng FC từ "${importPreview.fileName}" (năm ${importPreview.detectedYear})!`,
    });
    setImportPreview(null);
  };
  const startEditRowTop = (row: MatrixRow) => {
    if (!canEdit) { setMsg({ type: 'err', text: 'Bạn không có quyền sửa dòng Orders Forecast.' }); return; }
    setEditingRowKey(row.key);
    setNewBuyer(row.buyer_name);
    setNewModel(row.model);
    setNewItem(row.item);
    setNewColor(row.color);
    try {
      window.scrollTo({ top: 0, behavior: 'smooth' });
    } catch {}
  };

  const cancelEditRowTop = () => {
    setEditingRowKey(null);
    setNewBuyer('ON');
    setNewModel('');
    setNewItem('');
    setNewColor('');
  };

  const updateRowIdentity = async (
    oldRow: MatrixRow,
    nextBuyerRaw: string,
    nextModelRaw: string,
    nextItemRaw: string,
    nextColorRaw: string
  ) => {
    if (!canEdit) { setMsg({ type: 'err', text: 'Bạn không có quyền sửa dòng Orders Forecast.' }); return false; }
    const b = nextBuyerRaw.trim().toUpperCase();
    const m = nextModelRaw.trim();
    const it = nextItemRaw.trim();
    const col = nextColorRaw.trim();
    if (!b || !m) {
      setMsg({ type: 'err', text: 'BUYER và MODEL không được để trống.' });
      return false;
    }
    const newStyleName = [m, it, col].filter(Boolean).join(' | ');
    const newKey = `${b}||${newStyleName}`;
    if (newKey === oldRow.key) {
      setEditingRowKey(null);
      setInlineEditKey(null);
      return true;
    }
    if (rows.some((r) => r.key === newKey)) {
      setMsg({ type: 'err', text: `Dòng "${newStyleName}" của ${b} đã có sẵn trong bảng.` });
      return false;
    }

    setSaving(true);
    const { error } = await supabase
      .from('style_forecasts')
      .update({ buyer_name: b, style_name: newStyleName })
      .eq('buyer_name', oldRow.buyer_name)
      .eq('style_name', oldRow.style_name);
    setSaving(false);

    if (error) {
      setMsg({ type: 'err', text: `Lỗi cập nhật dòng: ${error.message}` });
      return false;
    }

    setRows((prev) =>
      sortRows(
        prev.map((r) =>
          r.key === oldRow.key
            ? { ...r, key: newKey, buyer_name: b, style_name: newStyleName, model: m, item: it, color: col }
            : r
        )
      )
    );
    setEditingRowKey(null);
    setInlineEditKey(null);
    setNewBuyer('ON');
    setNewModel('');
    setNewItem('');
    setNewColor('');
    setMsg({ type: 'ok', text: `Đã cập nhật "${oldRow.style_name}" → "${newStyleName}" (${b})!` });
    return true;
  };

  const confirmEditRowTop = async () => {
    if (!editingRowKey) return;
    const oldRow = rows.find((r) => r.key === editingRowKey);
    if (!oldRow) { cancelEditRowTop(); return; }
    await updateRowIdentity(oldRow, newBuyer, newModel, newItem, newColor);
  };

  const openAddModal = () => {
    setNewBuyer('ON');
    setNewModel('');
    setNewItem('');
    setNewColor('');
    setShowAddModal(true);
  };

  const confirmAddRow = async () => {
    if (!canCreate) { setMsg({ type: 'err', text: 'Bạn không có quyền thêm dòng mới Orders Forecast.' }); return; }
    const b = newBuyer.trim().toUpperCase();
    const m = newModel.trim();
    const it = newItem.trim();
    const col = newColor.trim();
    if (!b || !m) return;
    const styleName = [m, it, col].filter(Boolean).join(' | ');
    const k = `${b}||${styleName}`;
    if (rows.some((r) => r.key === k)) {
      setMsg({ type: 'err', text: `Dòng "${styleName}" của ${b} đã có sẵn trong bảng.` });
      return;
    }

    const newRow: MatrixRow = {
      key: k,
      buyer_name: b,
      style_name: styleName,
      model: m,
      item: it,
      color: col,
      est_unit_price: 0,
      months: {},
    };

    setSaving(true);
    const { error } = await supabase.from('style_forecasts').upsert(
      {
        buyer_name: b,
        style_name: styleName,
        est_unit_price: 0,
        month_key: `${year}-01`,
        forecast_qty: 0,
      },
      { onConflict: 'buyer_name,style_name,month_key' }
    );
    setSaving(false);

    if (error) {
      setMsg({ type: 'err', text: `Lỗi thêm dòng: ${error.message}` });
      return;
    }

    setRows((prev) => sortRows([...prev, newRow]));
    setShowAddModal(false);
    setMsg({ type: 'ok', text: `Đã thêm và lưu dòng "${styleName}" (${b})!` });
  };

  const updateQty = (key: string, monthKey: string, val: string) => {
    const cleaned = val.replace(/,/g, '').replace(/-/g, '').trim();
    const num = Math.max(0, parseInt(cleaned || '0', 10) || 0);
    setRows((prev) =>
      prev.map((r) =>
        r.key === key ? { ...r, months: { ...r.months, [monthKey]: num } } : r
      )
    );
  };

  const saveCellOnBlur = async (row: MatrixRow, monthKey: string) => {
    if (!canEdit) return;
    const qty = row.months[monthKey] || 0;
    setSaving(true);
    const { error } = await supabase.from('style_forecasts').upsert(
      {
        buyer_name: row.buyer_name,
        style_name: row.style_name,
        est_unit_price: row.est_unit_price || 0,
        month_key: monthKey,
        forecast_qty: qty,
      },
      { onConflict: 'buyer_name,style_name,month_key' }
    );
    setSaving(false);
    if (error) {
      setMsg({ type: 'err', text: `Lỗi lưu ô ${monthKey}: ${error.message}` });
    } else {
      setMsg({ type: 'ok', text: `Đã lưu ${row.item || row.model} (${monthKey}): ${qty.toLocaleString('en-US')}` });
    }
  };

  const updateUnitPriceLocal = (key: string, val: string) => {
    const cleaned = val.replace(/[^0-9.]/g, '');
    const num = Math.max(0, parseFloat(cleaned || '0') || 0);
    setRows((prev) => prev.map((r) => (r.key === key ? { ...r, est_unit_price: num } : r)));
  };

  const saveUnitPriceOnBlur = async (row: MatrixRow, targetYear?: string) => {
    if (!canEdit) return;
    const price = Number(row.est_unit_price) || 0;
    const keysToUpdate = targetYear ? MONTHS.map((m) => `${targetYear}-${m}`) : monthKeys;
    setSaving(true);
    const { error } = await supabase
      .from('style_forecasts')
      .update({ est_unit_price: price })
      .eq('buyer_name', row.buyer_name)
      .eq('style_name', row.style_name)
      .in('month_key', keysToUpdate);
    setSaving(false);
    if (error) {
      setMsg({ type: 'err', text: `Lỗi lưu giá ${row.model} - ${row.color}: ${error.message}` });
    } else {
      setMsg({
        type: 'ok',
        text: `Đã lưu Est. Price${targetYear ? ` (${targetYear})` : ''} ${row.model} | ${row.color || row.item}: $${price.toFixed(2)}`,
      });
    }
  };

  const applyModelPrice = async (groupKey: string, items: MatrixRow[], targetYear?: string) => {
    const raw = modelPriceInputs[groupKey] || '';
    const price = Math.max(0, parseFloat(raw.replace(/[^0-9.]/g, '') || '0') || 0);
    if (price <= 0) return;
    const keysToUpdate = targetYear ? MONTHS.map((m) => `${targetYear}-${m}`) : monthKeys;

    setSaving(true);
    setMsg(null);
    for (const r of items) {
      const { error } = await supabase
        .from('style_forecasts')
        .update({ est_unit_price: price })
        .eq('buyer_name', r.buyer_name)
        .eq('style_name', r.style_name)
        .in('month_key', keysToUpdate);
      if (error) {
        setSaving(false);
        setMsg({ type: 'err', text: `Lỗi áp giá cho ${r.style_name}: ${error.message}` });
        return;
      }
    }
    setSaving(false);

    const itemKeys = new Set(items.map((i) => i.key));
    setRows((prev) => prev.map((r) => (itemKeys.has(r.key) ? { ...r, est_unit_price: price } : r)));
    setModelPriceInputs((prev) => ({ ...prev, [groupKey]: '' }));
    setMsg({
      type: 'ok',
      text: `Đã áp dụng & lưu giá $${price.toFixed(2)}${targetYear ? ` (năm ${targetYear})` : ''} cho ${items.length} màu!`,
    });
  };
  const filteredRows = useMemo(() => {
    return rows.filter((r) => buyerFilter === 'ALL' || r.buyer_name === buyerFilter);
  }, [rows, buyerFilter]);

  const existingModels = useMemo(() => {
    const set = new Set<string>();
    rows.forEach((r) => {
      if (r.model && r.model.trim()) set.add(r.model.trim());
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [rows]);
  const groupedSections = useMemo(() => {
    const groups: Array<{
      groupKey: string;
      buyer: string;
      modelLabel: string;
      items: MatrixRow[];
      subByMonth: Record<string, number>;
      subTotal: number;
    }> = [];
    const map = new Map<string, typeof groups[number]>();

    for (const r of filteredRows) {
      const mLabel = getModelGroupKey(r.model);
      const gk = `${r.buyer_name}||${mLabel}`;
      let g = map.get(gk);
      if (!g) {
        const subByMonth: Record<string, number> = {};
        for (const mk of monthKeys) subByMonth[mk] = 0;
        g = { groupKey: gk, buyer: r.buyer_name, modelLabel: mLabel, items: [], subByMonth, subTotal: 0 };
        map.set(gk, g);
        groups.push(g);
      }
      g.items.push(r);
      for (const mk of monthKeys) {
        const q = r.months[mk] || 0;
        g.subByMonth[mk] += q;
        g.subTotal += q;
      }
    }
    return groups;
  }, [filteredRows, monthKeys]);

  const totals = useMemo(() => {
    const byMonth: Record<string, number> = {};
    let grandQty = 0;
    const allSelectedMonthKeys = selectedYears.flatMap((yr) =>
      Array.from({ length: 12 }, (_, i) => `${yr}-${String(i + 1).padStart(2, '0')}`)
    );
    for (const mk of allSelectedMonthKeys) byMonth[mk] = 0;

    for (const r of filteredRows) {
      for (const mk of allSelectedMonthKeys) {
        const q = r.months[mk] || 0;
        byMonth[mk] += q;
        grandQty += q;
      }
    }
    return { byMonth, grandQty };
  }, [filteredRows, selectedYears]);

  const allVisibleKeys = useMemo(() => filteredRows.map((r) => r.key), [filteredRows]);
  const allVisibleSelected =
    allVisibleKeys.length > 0 && allVisibleKeys.every((k) => selectedKeys.has(k));

  const toggleSelectAll = () => {
    setSelectedKeys((prev) => {
      const next = new Set(prev);
      if (allVisibleSelected) {
        allVisibleKeys.forEach((k) => next.delete(k));
      } else {
        allVisibleKeys.forEach((k) => next.add(k));
      }
      return next;
    });
  };

  const toggleSelectRow = (key: string) => {
    setSelectedKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const openBulkEdit = () => {
    setBulkBuyer('');
    setBulkModel('');
    setBulkItem('');
    setBulkColor('');
    setShowBulkEdit(true);
  };

  const applyBulkEdit = async () => {
    if (selectedKeys.size === 0) return;
    if (!bulkBuyer && !bulkModel.trim() && !bulkItem.trim() && !bulkColor.trim()) {
      setShowBulkEdit(false);
      return;
    }

    setSaving(true);
    setMsg(null);
    const selectedRows = rows.filter((r) => selectedKeys.has(r.key));
    const updatedRows: MatrixRow[] = [];

    for (const r of selectedRows) {
      const b = bulkBuyer ? bulkBuyer.toUpperCase() : r.buyer_name;
      const m = bulkModel.trim() ? bulkModel.trim() : r.model;
      const it = bulkItem.trim() ? bulkItem.trim() : r.item;
      const col = bulkColor.trim() ? bulkColor.trim() : r.color;
      const styleName = [m, it, col].filter(Boolean).join(' | ');
      const newKey = `${b}||${styleName}`;

      if (newKey !== r.key) {
        await supabase
          .from('style_forecasts')
          .delete()
          .eq('buyer_name', r.buyer_name)
          .eq('style_name', r.style_name)
          .like('month_key', `${year}-%`);
      }

      updatedRows.push({
        ...r,
        buyer_name: b,
        model: m,
        item: it,
        color: col,
        style_name: styleName,
        key: newKey,
      });
    }

    const err = await upsertRowsToDb(updatedRows, monthKeys);
    setSaving(false);

    if (err) {
      setMsg({ type: 'err', text: `Lỗi lưu Bulk Edit: ${err.message}` });
      return;
    }

    const updatedByOldKey = new Map<string, MatrixRow>();
    selectedRows.forEach((oldR, idx) => updatedByOldKey.set(oldR.key, updatedRows[idx]));

    setRows((prev) =>
      sortRows(prev.map((r) => updatedByOldKey.get(r.key) || r))
    );
    setSelectedKeys(new Set());
    setShowBulkEdit(false);
    setMsg({
      type: 'ok',
      text: `Đã cập nhật và lưu ${updatedRows.length} dòng!`,
    });
  };

  const openDeleteModal = () => {
    if (!canDelete) { setMsg({ type: 'err', text: 'Bạn không có quyền xóa dữ liệu Orders Forecast.' }); return; }
    if (selectedKeys.size === 0) return;
    setDeleteReason('');
    setShowDeleteModal(true);
  };

  const confirmDeleteSelected = async () => {
    if (!canDelete) { setMsg({ type: 'err', text: 'Bạn không có quyền xóa dữ liệu Orders Forecast.' }); return; }
    const reason = deleteReason.trim();
    if (!reason || selectedKeys.size === 0) return;

    setSaving(true);
    setMsg(null);
    const toDelete = rows.filter((r) => selectedKeys.has(r.key));

    for (const r of toDelete) {
      const { error } = await supabase
        .from('style_forecasts')
        .delete()
        .eq('buyer_name', r.buyer_name)
        .eq('style_name', r.style_name)
        .like('month_key', `${year}-%`);
      if (error) {
        setSaving(false);
        setMsg({ type: 'err', text: `Lỗi xóa ${r.style_name}: ${error.message}` });
        return;
      }
    }

    setSaving(false);
    setRows((prev) => prev.filter((r) => !selectedKeys.has(r.key)));
    setSelectedKeys(new Set());
    setShowDeleteModal(false);
    setDeleteReason('');
    setMsg({
      type: 'ok',
      text: `Đã xóa ${toDelete.length} dòng khỏi hệ thống. Lý do: "${reason}"`,
    });
  };

  const handleExportForecast = () => {
    if (selectedYears.length === 0) return;
    const url = `/api/forecast/export?years=${encodeURIComponent(selectedYears.join(','))}&buyer=${encodeURIComponent(buyerFilter)}`;
    window.open(url, '_blank');
    setMsg({
      type: 'ok',
      text: `Đang tải file Excel theo template gốc: WSV_ORDER_FORECAST_${selectedYears.join('_')}.xlsx`,
    });
  };
  if (authLoading) {
    return (
      <div className="p-8 max-w-lg mx-auto text-center text-sm text-slate-500">
        Đang kiểm tra quyền truy cập...
      </div>
    );
  }

  if (!canView) {
    if (typeof window !== 'undefined') window.location.replace('/');
    return null;
  }
  return (
    <div className="h-screen overflow-hidden flex flex-col bg-slate-50 p-4 md:p-6">
      <div className="max-w-[1700px] w-full mx-auto flex-1 min-h-0 flex flex-col gap-3">
        <div className="shrink-0 space-y-3">
        {/* Header */}
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <div className="text-xs text-slate-500">
              <Link href="/" className="hover:underline">Shipping Portal</Link> &gt; Orders Forecast
            </div>
            <h1 className="text-2xl font-bold text-slate-900">WSV ORDER FORECAST {selectedYears.join(', ')}</h1>
            <p className="text-xs text-slate-500">
              Nhập trực tiếp vào ô sẽ tự động lưu. Các thao tác con đều có nút Lưu / Đóng riêng.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            {saving && (
              <span className="text-xs font-medium text-blue-600 animate-pulse mr-1">
                Đang lưu...
              </span>
            )}
            <select
              value={buyerFilter}
              onChange={(e) => setBuyerFilter(e.target.value)}
              className="px-3 py-1.5 text-sm rounded-lg border border-slate-300 bg-white"
            >
              <option value="ALL">All Buyers</option>
              <option value="ON">ON</option>
              <option value="ASP">ASP</option>
            </select>
            <div className="flex items-center gap-2 px-3 py-1.5 text-sm rounded-lg border border-slate-300 bg-white">
              {AVAILABLE_YEARS.map((y) => (
                <label key={y} className="flex items-center gap-1 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={selectedYears.includes(y)}
                    onChange={() => toggleYear(y)}
                    className="rounded border-slate-300 text-blue-600 focus:ring-blue-500 cursor-pointer"
                  />
                  <span className={selectedYears.includes(y) ? 'font-semibold text-slate-900' : 'text-slate-500'}>
                    {y}
                  </span>
                </label>
              ))}
            </div>
            {canEdit && (

            <button
              type="button"
              onClick={openBulkEdit}
              disabled={selectedKeys.size === 0}
              className="px-3 py-1.5 text-sm font-semibold rounded-lg bg-indigo-600 text-white hover:bg-indigo-700 disabled:opacity-40 disabled:cursor-not-allowed"
            >
              Bulk Edit{selectedKeys.size > 0 ? ` (${selectedKeys.size})` : ''}
            </button>
            )}
            {canDelete && selectedKeys.size > 0 && (
              <button
                type="button"
                onClick={openDeleteModal}
                className="px-3 py-1.5 text-sm font-semibold rounded-lg bg-rose-600 text-white hover:bg-rose-700"
              >
                Delete ({selectedKeys.size})
              </button>
            )}
            {canCreate && (
              <>
                <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleImportFile}
              className="hidden"
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="px-3 py-1.5 text-sm font-semibold rounded-lg bg-emerald-600 text-white hover:bg-emerald-700"
            >
              Import Forecast
            </button>
              </>
            )}
            {canExport && (
              <button
              type="button"
              onClick={handleExportForecast}
              className="px-3 py-1.5 text-sm font-semibold rounded-lg bg-sky-600 text-white hover:bg-sky-700"
            >
              Export FC
            </button>
            )}
          </div>
        </div>

        {/* Tabs: 2 sheet rieng biet tren cung 1 trang */}
        <div className="flex items-center gap-2 border-b border-slate-200 pb-2">
          <button
            type="button"
            onClick={() => setActiveTab('forecast')}
            className={`px-5 py-2 text-sm font-bold rounded-lg transition-all cursor-pointer ${
              activeTab === 'forecast'
                ? 'bg-[#0B1F3A] text-white shadow-md ring-2 ring-[#0B1F3A]/20'
                : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-100 hover:text-slate-900'
            }`}
          >
            Orders Forecast
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('price')}
            className={`px-5 py-2 text-sm font-bold rounded-lg transition-all cursor-pointer ${
              activeTab === 'price'
                ? 'bg-emerald-600 text-white shadow-md ring-2 ring-emerald-600/20'
                : 'bg-white text-slate-600 border border-slate-200 hover:bg-emerald-50 hover:text-emerald-700'
            }`}
          >
            Estimated Price
          </button>
        </div>
        {activeTab === 'forecast' && (
        <React.Fragment>
        {/* Summary KPI */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <div className="text-xs text-slate-500">Total Models</div>
            <div className="text-2xl font-bold text-slate-900 mt-1">{groupedSections.length}</div>
          </div>
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <div className="text-xs text-slate-500">Total Items (SKU / Color)</div>
            <div className="text-2xl font-bold text-slate-900 mt-1">{filteredRows.length}</div>
          </div>
          <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
            <div className="text-xs text-slate-500">Grand Total FC ({selectedYears.join(', ')})</div>
            <div className="text-2xl font-bold text-slate-900 mt-1">
              {Math.round(totals.grandQty).toLocaleString('en-US')} PRS
            </div>
          </div>
        </div>

        {msg && (
          <div
            className={`px-4 py-2 rounded-lg text-sm ${
              msg.type === 'ok'
                ? 'bg-emerald-50 text-emerald-800 border border-emerald-200'
                : 'bg-red-50 text-red-700 border border-red-200'
            }`}
          >
            {msg.text}
          </div>
        )}

        {/* Add row bar (nhap tay truc tiep) */}
        <div className="bg-white rounded-xl border border-slate-200 p-3 shadow-sm flex flex-wrap items-center gap-2">
          <select
            value={newBuyer}
            onChange={(e) => setNewBuyer(e.target.value)}
            className="px-2.5 py-1.5 text-sm rounded-lg border border-slate-300 bg-white"
          >
            <option value="ON">ON</option>
            <option value="ASP">ASP</option>
          </select>
          <input
            type="text"
            list="forecast-model-options"
            placeholder="Chọn hoặc nhập MODEL mới..."
            value={newModel}
            onChange={(e) => setNewModel(e.target.value)}
            className="px-3 py-1.5 text-sm rounded-lg border border-slate-300 flex-1 min-w-[200px]"
          />
          <datalist id="forecast-model-options">
            {existingModels.map((m) => (
              <option key={m} value={m} />
            ))}
          </datalist>
          <input
            type="text"
            placeholder="ITEM (vd: 3UG10016459)"
            value={newItem}
            onChange={(e) => setNewItem(e.target.value)}
            className="px-3 py-1.5 text-sm rounded-lg border border-slate-300 w-44"
          />
          <input
            type="text"
            placeholder="COLOR (vd: White | Black)"
            value={newColor}
            onChange={(e) => setNewColor(e.target.value)}
            className="px-3 py-1.5 text-sm rounded-lg border border-slate-300 w-48"
          />
          {editingRowKey ? (
            <>
              <button
                type="button"
                onClick={confirmEditRowTop}
                disabled={!newModel.trim() || saving}
                className="px-3 py-1.5 text-sm font-medium rounded-lg bg-blue-600 text-white hover:bg-blue-700 disabled:opacity-40"
              >
                {saving ? 'Đang lưu...' : 'Lưu sửa'}
              </button>
              <button
                type="button"
                onClick={cancelEditRowTop}
                disabled={saving}
                className="px-3 py-1.5 text-sm font-medium rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-50"
              >
                Hủy
              </button>
            </>
          ) : (
            canCreate && (
              <button
                type="button"
                onClick={confirmAddRow}
                disabled={!newModel.trim() || saving}
                className="px-3 py-1.5 text-sm font-medium rounded-lg bg-slate-800 text-white hover:bg-slate-900 disabled:opacity-40"
              >
                {saving ? 'Đang lưu...' : '+ Add Row'}
              </button>
            )
          )}
        </div>
        </React.Fragment>
        )}
        </div>
        <div className="flex-1 min-h-0 overflow-y-auto space-y-4 pr-1">
        {activeTab === 'forecast' && (
        <React.Fragment>
        {/* Matrix Tables - tach rieng tung nam xep chong tren/duoi giong file Excel */}
        {loading ? (
          <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-8 text-center text-slate-400 text-sm">
            Đang tải dữ liệu...
          </div>
        ) : (
          selectedYears.map((yr) => {
            const yrMonthKeys = MONTHS.map((m) => `${yr}-${m}`);
            const yrRows = filteredRows.filter((r) =>
              yrMonthKeys.some((mk) => (r.months[mk] || 0) > 0)
            );

            // Gom nhom theo Model cho rieng nam yr
            const yrGroups: Array<{
              groupKey: string;
              buyer: string;
              modelLabel: string;
              items: MatrixRow[];
              subByMonth: Record<string, number>;
              subTotal: number;
            }> = [];
            const gMap = new Map<string, typeof yrGroups[number]>();

            for (const r of yrRows) {
              const mLabel = getModelGroupKey(r.model);
              const gk = `${r.buyer_name}||${mLabel}`;
              let g = gMap.get(gk);
              if (!g) {
                const subByMonth: Record<string, number> = {};
                for (const mk of yrMonthKeys) subByMonth[mk] = 0;
                g = { groupKey: gk, buyer: r.buyer_name, modelLabel: mLabel, items: [], subByMonth, subTotal: 0 };
                gMap.set(gk, g);
                yrGroups.push(g);
              }
              g.items.push(r);
              for (const mk of yrMonthKeys) {
                const q = r.months[mk] || 0;
                g.subByMonth[mk] += q;
                g.subTotal += q;
              }
            }

            const yrByMonth: Record<string, number> = {};
            let yrGrandQty = 0;
            for (const mk of yrMonthKeys) yrByMonth[mk] = 0;
            for (const r of yrRows) {
              for (const mk of yrMonthKeys) {
                const q = r.months[mk] || 0;
                yrByMonth[mk] += q;
                yrGrandQty += q;
              }
            }

            return (
              <div key={yr} className="space-y-1.5">
                <div className="flex items-center justify-between px-1">
                  <h2 className="text-base font-bold text-slate-900 tracking-wide">
                    WSV ORDER FORECAST {yr}
                  </h2>
                  <span className="text-xs font-semibold text-slate-600">
                    {yrRows.length} dòng — Tổng: {Math.round(yrGrandQty).toLocaleString('en-US')} PRS
                  </span>
                </div>
                <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-x-auto">
                  <table className="w-full text-xs text-left border-collapse">
                    <thead className="bg-[#0B1F3A] text-white sticky top-0 z-20">
                      <tr>
                        <th className="py-2.5 px-2 text-center border-r border-slate-700 sticky left-0 bg-[#0B1F3A] z-30 w-10">
                          <input
                            type="checkbox"
                            checked={yrRows.length > 0 && yrRows.every((r) => selectedKeys.has(r.key))}
                            onChange={() => {
                              const yrKeys = yrRows.map((r) => r.key);
                              const allIn = yrKeys.length > 0 && yrKeys.every((k) => selectedKeys.has(k));
                              setSelectedKeys((prev) => {
                                const next = new Set(prev);
                                if (allIn) yrKeys.forEach((k) => next.delete(k));
                                else yrKeys.forEach((k) => next.add(k));
                                return next;
                              });
                            }}
                            className="rounded border-slate-400 text-indigo-600 focus:ring-indigo-500 cursor-pointer"
                            title={`Chọn tất cả năm ${yr}`}
                          />
                        </th>
                        <th className="py-2.5 px-3 border-r border-slate-700 sticky left-[40px] bg-[#0B1F3A] z-10 w-16">BUYER</th>
                        <th className="py-2.5 px-3 border-r border-slate-700 min-w-[180px] sticky left-[104px] bg-[#0B1F3A] z-10">MODEL</th>
                        <th className="py-2.5 px-3 border-r border-slate-700 min-w-[125px]">ITEM</th>
                        <th className="py-2.5 px-3 border-r border-slate-700 min-w-[150px]">COLOR</th>
                        {yrMonthKeys.map((mk, mIdx) => (
                          <th key={mk} className="py-2.5 px-1.5 text-right border-r border-slate-700 min-w-[70px]">
                            {MONTH_LABELS[mIdx]}-{yr.slice(2)}
                          </th>
                        ))}
                        <th className="py-2.5 px-3 text-right min-w-[85px]">TOTAL</th>
                      </tr>
                    </thead>
                    <tbody>
                      {yrGroups.length === 0 ? (
                        <tr>
                          <td colSpan={18} className="py-6 text-center text-slate-400">
                            Chưa có dữ liệu FC cho năm {yr}.
                          </td>
                        </tr>
                      ) : (
                        yrGroups.map((group) => (
                          <React.Fragment key={group.groupKey}>
                            {group.items.map((r) => {
                              const rowQty = yrMonthKeys.reduce((s, mk) => s + (r.months[mk] || 0), 0);
                              const isChecked = selectedKeys.has(r.key);
                              return (
                                <tr
                                  key={`${yr}-${r.key}`}
                                  className={`border-b border-slate-200 hover:bg-blue-50/40 ${
                                    isChecked ? 'bg-blue-50/70' : ''
                                  }`}
                                >
                                  <td
                                    className={`py-1.5 px-2 text-center border-r border-slate-200 sticky left-0 z-10 ${
                                      isChecked ? 'bg-blue-50' : 'bg-white'
                                    }`}
                                  >
                                    <input
                                      type="checkbox"
                                      checked={isChecked}
                                      onChange={() => toggleSelectRow(r.key)}
                                      className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500 cursor-pointer"
                                    />
                                  </td>
                                  <td
                                    className={`py-1.5 px-3 font-bold text-slate-800 border-r border-slate-200 sticky left-[40px] ${
                                      isChecked ? 'bg-blue-50' : 'bg-white'
                                    }`}
                                  >
                                    {r.buyer_name}
                                  </td>
                                  <td
                                    className={`py-1.5 px-3 text-slate-800 border-r border-slate-200 sticky left-[104px] ${
                                      isChecked ? 'bg-blue-50' : 'bg-white'
                                    }`}
                                  >
                                    {inlineEditKey === r.key ? (
                                      <input
                                        type="text"
                                        autoFocus
                                        list="forecast-model-options"
                                        value={inlineModelVal}
                                        onChange={(e) => setInlineModelVal(e.target.value)}
                                        onBlur={() => {
                                          const val = inlineModelVal.trim();
                                          if (val && val !== r.model) {
                                            void updateRowIdentity(r, r.buyer_name, val, r.item, r.color);
                                          } else {
                                            setInlineEditKey(null);
                                          }
                                        }}
                                        onKeyDown={(e) => {
                                          if (e.key === 'Enter') {
                                            const val = inlineModelVal.trim();
                                            if (val && val !== r.model) {
                                              void updateRowIdentity(r, r.buyer_name, val, r.item, r.color);
                                            } else {
                                              setInlineEditKey(null);
                                            }
                                          } else if (e.key === 'Escape') {
                                            setInlineEditKey(null);
                                          }
                                        }}
                                        className="w-full min-w-[140px] px-1.5 py-0.5 text-xs border border-blue-400 rounded bg-white text-slate-800 focus:outline-none focus:ring-1 focus:ring-blue-500"
                                      />
                                    ) : (
                                      <div className="flex items-center justify-between gap-1 group">
                                        <span
                                          onDoubleClick={() => {
                                            if (!canEdit) return;
                                            setInlineEditKey(r.key);
                                            setInlineModelVal(r.model);
                                          }}
                                          title={canEdit ? 'Nhấp đúp để sửa trực tiếp tên MODEL' : undefined}
                                          className={canEdit ? 'cursor-text flex-1' : 'flex-1'}
                                        >
                                          {r.model}
                                        </span>
                                        {canEdit && (
                                          <button
                                            type="button"
                                            onClick={(e) => {
                                              e.stopPropagation();
                                              startEditRowTop(r);
                                            }}
                                            title="Đưa dòng này lên thanh phía trên để sửa"
                                            className="opacity-0 group-hover:opacity-100 px-1.5 py-0.5 text-[10px] rounded border border-slate-300 bg-slate-50 text-slate-600 hover:bg-blue-50 hover:text-blue-700 hover:border-blue-300 transition-opacity"
                                          >
                                            Sửa
                                          </button>
                                        )}
                                      </div>
                                    )}
                                  </td>
                                  <td className="py-1.5 px-3 font-mono text-[11px] text-slate-700 border-r border-slate-200">
                                    {r.item || '-'}
                                  </td>
                                  <td className="py-1.5 px-3 text-slate-700 border-r border-slate-200">
                                    {r.color || '-'}
                                  </td>
                                  {yrMonthKeys.map((mk) => (
                                    <td key={mk} className="py-1 px-1 text-right border-r border-slate-100">
                                      <input
                                        type="text"
                                        inputMode="numeric"
                                        value={r.months[mk] ? r.months[mk].toLocaleString('en-US') : ''}
                                        onChange={(e) => updateQty(r.key, mk, e.target.value)}
                                        onBlur={() => saveCellOnBlur(r, mk)}
                                        className="w-16 text-right px-1 py-0.5 rounded bg-transparent hover:bg-slate-100 focus:bg-white focus:ring-1 focus:ring-blue-500 outline-none text-slate-800"
                                        placeholder="-"
                                      />
                                    </td>
                                  ))}
                                  <td className="py-1.5 px-3 text-right font-semibold text-slate-900 bg-slate-50/60">
                                    {fmtNum(rowQty)}
                                  </td>
                                </tr>
                              );
                            })}
                            <tr className="bg-slate-200/80 font-bold text-slate-900 border-b border-slate-300">
                              <td className="py-1.5 px-3 sticky left-0 bg-slate-200/80 border-r border-slate-300"></td>
                              <td colSpan={4} className="py-1.5 px-3 border-r border-slate-300">
                                Total {group.modelLabel}
                              </td>
                              {yrMonthKeys.map((mk) => (
                                <td key={mk} className="py-1.5 px-2 text-right border-r border-slate-300/60">
                                  {fmtNum(group.subByMonth[mk] || 0)}
                                </td>
                              ))}
                              <td className="py-1.5 px-3 text-right">{fmtNum(group.subTotal)}</td>
                            </tr>
                          </React.Fragment>
                        ))
                      )}
                    </tbody>
                    {yrRows.length > 0 && (
                      <tfoot className="bg-[#0B1F3A] font-bold text-white border-t-2 border-slate-900">
                        <tr>
                          <td colSpan={5} className="py-2.5 px-3 tracking-wide">GRAND TOTAL {yr}</td>
                          {yrMonthKeys.map((mk) => (
                            <td key={mk} className="py-2.5 px-2 text-right">
                              {fmtNum(yrByMonth[mk] || 0)}
                            </td>
                          ))}
                          <td className="py-2.5 px-3 text-right">{fmtNum(yrGrandQty)}</td>
                        </tr>
                      </tfoot>
                    )}
                  </table>
                </div>
              </div>
            );
          })
        )}
        </React.Fragment>
        )}

        {activeTab === 'price' && !loading && (
          <div className="space-y-6 pt-1">
            {selectedYears.map((yr) => {
              const yrMonthKeys = MONTHS.map((m) => `${yr}-${m}`);
              const yrRows = filteredRows.filter((r) =>
                yrMonthKeys.some((mk) => (r.months[mk] || 0) > 0)
              );

              const yrGroups: Array<{
                groupKey: string;
                buyer: string;
                modelLabel: string;
                items: MatrixRow[];
              }> = [];
              const gMap = new Map<string, typeof yrGroups[number]>();

              for (const r of yrRows) {
                const mLabel = getModelGroupKey(r.model);
                const gk = `${yr}||${r.buyer_name}||${mLabel}`;
                let g = gMap.get(gk);
                if (!g) {
                  g = { groupKey: gk, buyer: r.buyer_name, modelLabel: mLabel, items: [] };
                  gMap.set(gk, g);
                  yrGroups.push(g);
                }
                g.items.push(r);
              }

              const yrTotalVal = yrGroups.reduce(
                (sumG, g) =>
                  sumG +
                  g.items.reduce((sumR, r) => {
                    const qty = yrMonthKeys.reduce((s, mk) => s + (r.months[mk] || 0), 0);
                    return sumR + qty * (Number(r.est_unit_price) || 0);
                  }, 0),
                0
              );

              return (
                <div key={`price-yr-${yr}`} className="space-y-1.5">
                  <div className="flex flex-wrap items-center justify-between gap-2 px-1">
                    <div>
                      <h2 className="text-base font-bold text-slate-900 tracking-wide">
                        ESTIMATED UNIT PRICE &amp; VALUE {yr}
                      </h2>
                      <p className="text-xs text-slate-500">
                        Nhập giá chung ở dòng <b>Model</b> để áp nhanh cho cả nhóm năm {yr}, hoặc sửa riêng từng <b>Màu</b> (tự động lưu khi rời ô).
                      </p>
                    </div>
                    <span className="text-xs font-bold text-emerald-700 bg-emerald-50 border border-emerald-200 px-3 py-1 rounded-lg">
                      Total Est. Value {yr}: $
                      {yrTotalVal.toLocaleString('en-US', {
                        minimumFractionDigits: 2,
                        maximumFractionDigits: 2,
                      })}
                    </span>
                  </div>

                  <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-x-auto">
                    <table className="w-full text-xs text-left border-collapse">
                      <thead className="bg-[#0B1F3A] text-white sticky top-0 z-20">
                        <tr>
                          <th className="py-2.5 px-3 border-r border-slate-700 w-16">BUYER</th>
                          <th className="py-2.5 px-3 border-r border-slate-700 min-w-[200px]">MODEL</th>
                          <th className="py-2.5 px-3 border-r border-slate-700 min-w-[130px]">ITEM</th>
                          <th className="py-2.5 px-3 border-r border-slate-700 min-w-[160px]">COLOR</th>
                          <th className="py-2.5 px-3 text-right border-r border-slate-700 w-28">
                            FC QTY ({yr})
                          </th>
                          <th className="py-2.5 px-3 text-right border-r border-slate-700 w-44">
                            EST. PRICE (USD/PRS)
                          </th>
                          <th className="py-2.5 px-3 text-right w-36">EST. AMOUNT (USD)</th>
                        </tr>
                      </thead>
                      <tbody>
                        {yrGroups.length === 0 ? (
                          <tr>
                            <td colSpan={7} className="py-6 text-center text-slate-400">
                              Chưa có dữ liệu FC năm {yr}.
                            </td>
                          </tr>
                        ) : (
                          yrGroups.map((group) => {
                            const groupTotalQty = group.items.reduce(
                              (s, r) => s + yrMonthKeys.reduce((ms, mk) => ms + (r.months[mk] || 0), 0),
                              0
                            );
                            const groupTotalVal = group.items.reduce((s, r) => {
                              const q = yrMonthKeys.reduce((ms, mk) => ms + (r.months[mk] || 0), 0);
                              return s + q * (Number(r.est_unit_price) || 0);
                            }, 0);

                            return (
                              <React.Fragment key={group.groupKey}>
                                <tr className="bg-slate-100 border-b border-slate-300 font-bold text-slate-900">
                                  <td className="py-1.5 px-3 border-r border-slate-200">{group.buyer}</td>
                                  <td colSpan={3} className="py-1.5 px-3 border-r border-slate-200">
                                    Model: {group.modelLabel}{' '}
                                    <span className="font-normal text-slate-500">({group.items.length} màu)</span>
                                  </td>
                                  <td className="py-1.5 px-3 text-right border-r border-slate-200">
                                    {fmtNum(groupTotalQty)}
                                  </td>
                                  <td className="py-1 px-2 border-r border-slate-200">
                                    <div className="flex items-center justify-end gap-1">
                                      <input
                                        type="text"
                                        inputMode="decimal"
                                        placeholder="Giá cả model..."
                                        value={modelPriceInputs[group.groupKey] || ''}
                                        onChange={(e) =>
                                          setModelPriceInputs((prev) => ({
                                            ...prev,
                                            [group.groupKey]: e.target.value,
                                          }))
                                        }
                                        className="w-24 text-right px-2 py-1 text-xs font-normal rounded border border-slate-300 bg-white focus:border-blue-500 focus:ring-1 focus:ring-blue-500 outline-none"
                                      />
                                      <button
                                        type="button"
                                        onClick={() => applyModelPrice(group.groupKey, group.items, yr)}
                                        disabled={!modelPriceInputs[group.groupKey] || saving}
                                        className="px-2 py-1 text-[11px] font-semibold rounded bg-blue-600 text-white hover:bg-blue-700 disabled:opacity-40"
                                      >
                                        Áp
                                      </button>
                                    </div>
                                  </td>
                                  <td className="py-1.5 px-3 text-right text-emerald-700">
                                    $
                                    {groupTotalVal.toLocaleString('en-US', {
                                      minimumFractionDigits: 2,
                                      maximumFractionDigits: 2,
                                    })}
                                  </td>
                                </tr>

                                {group.items.map((r) => {
                                  const rowQty = yrMonthKeys.reduce((s, mk) => s + (r.months[mk] || 0), 0);
                                  const price = Number(r.est_unit_price) || 0;
                                  const rowVal = rowQty * price;
                                  return (
                                    <tr
                                      key={`price-row-${yr}-${r.key}`}
                                      className="border-b border-slate-200 hover:bg-blue-50/40"
                                    >
                                      <td className="py-1.5 px-3 text-slate-600 border-r border-slate-200">
                                        {r.buyer_name}
                                      </td>
                                      <td className="py-1.5 px-3 text-slate-800 border-r border-slate-200">
                                        {r.model}
                                      </td>
                                      <td className="py-1.5 px-3 font-mono text-[11px] text-slate-700 border-r border-slate-200">
                                        {r.item || '-'}
                                      </td>
                                      <td className="py-1.5 px-3 text-slate-700 border-r border-slate-200">
                                        {r.color || '-'}
                                      </td>
                                      <td className="py-1.5 px-3 text-right text-slate-800 border-r border-slate-200">
                                        {fmtNum(rowQty)}
                                      </td>
                                      <td className="py-1 px-2 text-right border-r border-slate-200">
                                        <input
                                          type="text"
                                          inputMode="decimal"
                                          value={price > 0 ? String(price) : ''}
                                          onChange={(e) => updateUnitPriceLocal(r.key, e.target.value)}
                                          onBlur={() => saveUnitPriceOnBlur(r, yr)}
                                          placeholder="0.00"
                                          className="w-24 text-right px-2 py-0.5 rounded bg-transparent hover:bg-slate-100 focus:bg-white focus:ring-1 focus:ring-blue-500 outline-none text-slate-900 font-medium"
                                        />
                                      </td>
                                      <td className="py-1.5 px-3 text-right font-semibold text-slate-900 bg-slate-50/60">
                                        {rowVal > 0
                                          ? `$${rowVal.toLocaleString('en-US', {
                                              minimumFractionDigits: 2,
                                              maximumFractionDigits: 2,
                                            })}`
                                          : '-'}
                                      </td>
                                    </tr>
                                  );
                                })}
                              </React.Fragment>
                            );
                          })
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
              );
            })}
          </div>
        )}

              </div>
      </div>
      {/* Modal Add Row */}
      {showAddModal && (
        <div className="fixed inset-0 bg-slate-900/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-2xl shadow-xl w-full max-w-md overflow-hidden">
            <div className="px-5 py-4 bg-slate-800 text-white flex items-center justify-between">
              <h2 className="text-base font-bold">Thêm dòng Forecast mới</h2>
              <button
                type="button"
                onClick={() => setShowAddModal(false)}
                className="text-slate-300 hover:text-white text-lg leading-none"
              >
                ×
              </button>
            </div>
            <div className="p-5 space-y-3 text-sm">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">BUYER</label>
                <select
                  value={newBuyer}
                  onChange={(e) => setNewBuyer(e.target.value)}
                  className="w-full px-3 py-2 rounded-lg border border-slate-300 bg-white"
                >
                  <option value="ON">ON</option>
                  <option value="ASP">ASP</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">
                  MODEL <span className="text-rose-600">*</span>
                </label>
                <input
                  type="text"
                  value={newModel}
                  onChange={(e) => setNewModel(e.target.value)}
                  placeholder="vd: Cloudmonster 3 Hyper LS"
                  className="w-full px-3 py-2 rounded-lg border border-slate-300"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">ITEM</label>
                <input
                  type="text"
                  value={newItem}
                  onChange={(e) => setNewItem(e.target.value)}
                  placeholder="vd: 3UG10016459"
                  className="w-full px-3 py-2 rounded-lg border border-slate-300"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">COLOR</label>
                <input
                  type="text"
                  value={newColor}
                  onChange={(e) => setNewColor(e.target.value)}
                  placeholder="vd: White | Black"
                  className="w-full px-3 py-2 rounded-lg border border-slate-300"
                />
              </div>
            </div>
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowAddModal(false)}
                className="px-4 py-1.5 text-sm font-medium rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-100"
              >
                Đóng
              </button>
              <button
                type="button"
                onClick={confirmAddRow}
                disabled={!newModel.trim() || saving}
                className="px-4 py-1.5 text-sm font-semibold rounded-lg bg-slate-800 text-white hover:bg-slate-900 disabled:opacity-40"
              >
                {saving ? 'Đang lưu...' : 'Lưu'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Import Preview (Doi chieu New / Changed / Same) */}
      {importPreview && (
        <div className="fixed inset-0 bg-slate-900/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-2xl shadow-xl w-full max-w-5xl max-h-[88vh] flex flex-col overflow-hidden">
            <div className="px-5 py-4 bg-emerald-700 text-white flex items-center justify-between shrink-0">
              <div>
                <h2 className="text-base font-bold">Xác nhận &amp; Đối chiếu Import Forecast</h2>
                <p className="text-[11px] text-emerald-100">
                  {importPreview.fileName} — Năm {importPreview.detectedYear} ({importPreview.monthCount} cột tháng) — Đối chiếu theo BUYER / MODEL / ITEM / COLOR
                </p>
              </div>
              <button
                type="button"
                onClick={() => setImportPreview(null)}
                className="text-emerald-100 hover:text-white text-lg leading-none"
              >
                ×
              </button>
            </div>

            <div className="p-4 space-y-3 overflow-y-auto flex-1 text-sm text-slate-700">
              {/* Tom tat so luong */}
              <div className="grid grid-cols-2 md:grid-cols-5 gap-2 text-center">
                <div className="bg-slate-50 rounded-lg p-2.5 border border-slate-200">
                  <div className="text-[11px] text-slate-500">Tổng dòng file</div>
                  <div className="text-lg font-bold text-slate-900">{importPreview.rows.length}</div>
                </div>
                <div className="bg-slate-50 rounded-lg p-2.5 border border-slate-200">
                  <div className="text-[11px] text-slate-500">Tổng SL mới</div>
                  <div className="text-lg font-bold text-slate-900">
                    {Math.round(importPreview.totalQty).toLocaleString('en-US')}
                  </div>
                </div>
                <div className="bg-emerald-50 rounded-lg p-2.5 border border-emerald-200">
                  <div className="text-[11px] text-emerald-700 font-semibold">Mới (NEW)</div>
                  <div className="text-lg font-bold text-emerald-700">{importPreview.newCount}</div>
                </div>
                <div className="bg-amber-50 rounded-lg p-2.5 border border-amber-200">
                  <div className="text-[11px] text-amber-700 font-semibold">Thay đổi (CHANGED)</div>
                  <div className="text-lg font-bold text-amber-700">{importPreview.changedCount}</div>
                </div>
                <div className="bg-slate-100 rounded-lg p-2.5 border border-slate-200">
                  <div className="text-[11px] text-slate-600 font-semibold">Không đổi (SAME)</div>
                  <div className="text-lg font-bold text-slate-700">{importPreview.sameCount}</div>
                </div>
              </div>

              {/* Bang doi chieu chi tiet */}
              <div className="border border-slate-200 rounded-lg overflow-x-auto max-h-[52vh] overflow-y-auto">
                <table className="w-full text-xs text-left border-collapse">
                  <thead className="bg-slate-800 text-white sticky top-0 z-10">
                    <tr>
                      <th className="py-2 px-2.5 w-24">Trạng thái</th>
                      <th className="py-2 px-2.5 w-14">BUYER</th>
                      <th className="py-2 px-2.5 min-w-[150px]">MODEL</th>
                      <th className="py-2 px-2.5 min-w-[105px]">ITEM</th>
                      <th className="py-2 px-2.5 min-w-[110px]">COLOR</th>
                      <th className="py-2 px-2.5 text-right w-20">Tổng cũ</th>
                      <th className="py-2 px-2.5 text-right w-20">Tổng mới</th>
                      <th className="py-2 px-2.5 min-w-[200px]">Chi tiết thay đổi theo tháng</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {importPreview.diffItems.map((d) => {
                      const rowBg =
                        d.status === 'NEW'
                          ? 'bg-emerald-50/70'
                          : d.status === 'CHANGED'
                          ? 'bg-amber-50/70'
                          : 'bg-white text-slate-500';
                      const badgeCls =
                        d.status === 'NEW'
                          ? 'bg-emerald-600 text-white'
                          : d.status === 'CHANGED'
                          ? 'bg-amber-500 text-white'
                          : 'bg-slate-200 text-slate-700';
                      return (
                        <tr key={d.key} className={rowBg}>
                          <td className="py-2 px-2.5">
                            <span className={`inline-block px-2 py-0.5 rounded text-[10px] font-bold ${badgeCls}`}>
                              {d.status === 'NEW' ? 'MỚI' : d.status === 'CHANGED' ? 'THAY ĐỔI' : 'SAME'}
                            </span>
                          </td>
                          <td className="py-2 px-2.5 font-semibold">{d.buyer_name}</td>
                          <td className="py-2 px-2.5">{d.model}</td>
                          <td className="py-2 px-2.5 font-mono text-[11px]">{d.item || '-'}</td>
                          <td className="py-2 px-2.5">{d.color || '-'}</td>
                          <td className="py-2 px-2.5 text-right">{fmtNum(d.oldTotal)}</td>
                          <td className="py-2 px-2.5 text-right font-semibold">{fmtNum(d.newTotal)}</td>
                          <td className="py-2 px-2.5 text-[11px]">
                            {d.status === 'SAME' ? (
                              <span className="text-slate-400">Không thay đổi</span>
                            ) : d.changes.length === 0 ? (
                              <span className="text-emerald-700">Dòng mới (chưa có SL)</span>
                            ) : (
                              <div className="flex flex-wrap gap-1">
                                {d.changes.map((ch) => (
                                  <span
                                    key={ch.monthKey}
                                    className="px-1.5 py-0.5 rounded bg-white border border-slate-200 whitespace-nowrap"
                                  >
                                    <b>{ch.monthKey.slice(5)}/{ch.monthKey.slice(2, 4)}</b>:{' '}
                                    {d.status === 'NEW'
                                      ? ch.newQty.toLocaleString('en-US')
                                      : `${ch.oldQty.toLocaleString('en-US')} → ${ch.newQty.toLocaleString('en-US')}`}
                                  </span>
                                ))}
                              </div>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>

            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2 shrink-0">
              <button
                type="button"
                onClick={() => setImportPreview(null)}
                className="px-4 py-1.5 text-sm font-medium rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-100"
              >
                Đóng
              </button>
              <button
                type="button"
                onClick={confirmImport}
                disabled={saving}
                className="px-4 py-1.5 text-sm font-semibold rounded-lg bg-emerald-600 text-white hover:bg-emerald-700 disabled:opacity-50"
              >
                {saving ? 'Đang lưu...' : 'Lưu'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Bulk Edit */}
      {showBulkEdit && (
        <div className="fixed inset-0 bg-slate-900/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-2xl shadow-xl w-full max-w-md overflow-hidden">
            <div className="px-5 py-4 bg-[#0B1F3A] text-white flex items-center justify-between">
              <div>
                <h2 className="text-base font-bold">Bulk Edit ({selectedKeys.size} dòng)</h2>
                <p className="text-[11px] text-slate-300">
                  Chỉ nhập những trường anh muốn thay đổi. Ô để trống sẽ giữ nguyên.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowBulkEdit(false)}
                className="text-slate-300 hover:text-white text-lg leading-none"
              >
                ×
              </button>
            </div>
            <div className="p-5 space-y-3 text-sm">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">BUYER</label>
                <select
                  value={bulkBuyer}
                  onChange={(e) => setBulkBuyer(e.target.value)}
                  className="w-full px-3 py-2 rounded-lg border border-slate-300 bg-white"
                >
                  <option value="">-- Giữ nguyên --</option>
                  <option value="ON">ON</option>
                  <option value="ASP">ASP</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">MODEL</label>
                <input
                  type="text"
                  list="forecast-model-options"
                  value={bulkModel}
                  onChange={(e) => setBulkModel(e.target.value)}
                  placeholder="Để trống nếu giữ nguyên"
                  className="w-full px-3 py-2 rounded-lg border border-slate-300"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">ITEM</label>
                <input
                  type="text"
                  value={bulkItem}
                  onChange={(e) => setBulkItem(e.target.value)}
                  placeholder="Để trống nếu giữ nguyên"
                  className="w-full px-3 py-2 rounded-lg border border-slate-300"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">COLOR</label>
                <input
                  type="text"
                  value={bulkColor}
                  onChange={(e) => setBulkColor(e.target.value)}
                  placeholder="Để trống nếu giữ nguyên"
                  className="w-full px-3 py-2 rounded-lg border border-slate-300"
                />
              </div>
            </div>
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowBulkEdit(false)}
                className="px-4 py-1.5 text-sm font-medium rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-100"
              >
                Đóng
              </button>
              <button
                type="button"
                onClick={applyBulkEdit}
                disabled={saving}
                className="px-4 py-1.5 text-sm font-semibold rounded-lg bg-indigo-600 text-white hover:bg-indigo-700 disabled:opacity-50"
              >
                {saving ? 'Đang lưu...' : `Lưu (${selectedKeys.size} dòng)`}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Delete Reason */}
      {showDeleteModal && (
        <div className="fixed inset-0 bg-slate-900/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-2xl shadow-xl w-full max-w-md overflow-hidden">
            <div className="px-5 py-4 bg-rose-700 text-white flex items-center justify-between">
              <div>
                <h2 className="text-base font-bold">Xác nhận xóa ({selectedKeys.size} dòng)</h2>
                <p className="text-[11px] text-rose-100">
                  Vui lòng nhập lý do xóa trước khi thực hiện.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowDeleteModal(false)}
                className="text-rose-100 hover:text-white text-lg leading-none"
              >
                ×
              </button>
            </div>
            <div className="p-5 space-y-2 text-sm">
              <label className="block text-xs font-semibold text-slate-700">
                Comment / Lý do xóa <span className="text-rose-600">*</span>
              </label>
              <textarea
                rows={3}
                value={deleteReason}
                onChange={(e) => setDeleteReason(e.target.value)}
                placeholder="Ví dụ: Khách hàng hủy đơn / Nhập trùng mã SKU..."
                className="w-full px-3 py-2 rounded-lg border border-slate-300 focus:border-rose-500 focus:ring-1 focus:ring-rose-500 outline-none"
              />
            </div>
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowDeleteModal(false)}
                className="px-4 py-1.5 text-sm font-medium rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-100"
              >
                Đóng
              </button>
              <button
                type="button"
                onClick={confirmDeleteSelected}
                disabled={!deleteReason.trim() || saving}
                className="px-4 py-1.5 text-sm font-semibold rounded-lg bg-rose-600 text-white hover:bg-rose-700 disabled:opacity-40 disabled:cursor-not-allowed"
              >
                {saving ? 'Đang xóa...' : 'Xác nhận xóa'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}