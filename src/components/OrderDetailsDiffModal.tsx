'use client';

import React, { useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import { Upload } from 'lucide-react';
import { supabase } from '@/lib/supabase';

export interface SummaryRecordLite {
  factory_po_number: string;
  customer_po_number?: string | null;
  buyer_item_number?: string | null;
  warehouse_code?: string | null;
  shipment_method?: string | null;
  quantity_prs?: number | null;
  unit_price_usd?: number | null;
  final_destination_nxs?: string | null;
  old_swed?: string | null;
}

interface DiffItem {
  key: string;
  factoryPo: string;
  customerPo: string;
  buyerItem: string;
  warehouse: string;
  shipmentMethod: string;
  qty: number;
  oldPrice: number | null;
  newPrice: number | null;
  oldDest: string;
  newDest: string;
  priceChanged: boolean;
  destChanged: boolean;
  oldMode?: string;
  modeChanged?: boolean;
  multiPriceWarning: boolean;
  emptyPriceWarning: boolean;
  allPrices: number[];
  selected: boolean;
}

interface UnmatchedItem {
  key: string;
  customerPo: string;
  buyerItem: string;
  warehouse: string;
  shipmentMethod: string;
  qty: number;
  newPrice: number | null;
  newDest: string;
  multiPriceWarning: boolean;
  reason: string;
}

interface OrderDetailsDiffModalProps {
  records: SummaryRecordLite[];
  onUpdated: (updates: Array<{ factory_po_number: string; unit_price_usd?: number | null; final_destination_nxs?: string }>) => void;
}

function normText(v: unknown): string {
  return String(v ?? '').trim().toUpperCase();
}

function makeKey(po: unknown, item: unknown, wh: unknown, method: unknown, qty: number): string {
  return `${normText(po)}|${normText(item)}|${normText(wh)}|${normText(method)}|${Math.round(qty)}`;
}

export default function OrderDetailsDiffModal({ records, onUpdated }: OrderDetailsDiffModalProps) {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [open, setOpen] = useState(false);
  const [fileName, setFileName] = useState('');
  const [diffs, setDiffs] = useState<DiffItem[]>([]);
  const [unmatched, setUnmatched] = useState<UnmatchedItem[]>([]);
  const [activeTab, setActiveTab] = useState<'diff' | 'unmatched'>('diff');
  const [saving, setSaving] = useState(false);
  const [statusMsg, setStatusMsg] = useState('');

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setFileName(file.name);
    setStatusMsg('');

    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const sheetName = wb.SheetNames.includes('Result Set') ? 'Result Set' : wb.SheetNames[0];
      const ws = wb.Sheets[sheetName];
      const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '' });

      // 1. Gom nhóm theo PO # | Buyer Item # | Warehouse | Shipment Method
      const groupMap = new Map<
        string,
        {
          customerPo: string;
          buyerItem: string;
          warehouse: string;
          shipmentMethod: string;
          qty: number;
          prices: number[];
          dests: string[];
        }
      >();

      for (const row of rawRows) {
        const po = String(row['PO #'] ?? '').trim();
        if (!po) continue;
        const item = String(row['Buyer Item #'] ?? '').trim();
        const wh = String(row['Warehouse'] ?? '').trim();
        const method = String(row['Shipment Method'] ?? '').trim();
        const qty = Number(row['Quantity']) || 0;
        const gKey = `${normText(po)}|${normText(item)}|${normText(wh)}|${normText(method)}`;

        let g = groupMap.get(gKey);
        if (!g) {
          g = { customerPo: po, buyerItem: item, warehouse: wh, shipmentMethod: method, qty: 0, prices: [], dests: [] };
          groupMap.set(gKey, g);
        }
        g.qty += qty;

        const cpRaw = row['Confirmed Price'];
        if (cpRaw !== '' && cpRaw !== null && cpRaw !== undefined && !Number.isNaN(Number(cpRaw))) {
          const p = Math.round(Number(cpRaw) * 10000) / 10000;
          // Chỉ nhận Confirmed Price > 0; bỏ qua giá 0 hoặc trống để không báo nhầm nhiều giá
          if (p > 0 && !g.prices.includes(p)) g.prices.push(p);
        }

        const fd = String(row['Final Destination'] ?? '').trim();
        if (fd && !g.dests.includes(fd)) g.dests.push(fd);
      }

      // Bỏ qua các nhóm PO có tổng số lượng các size = 0
      for (const [k, g] of groupMap.entries()) {
        if ((Number(g.qty) || 0) <= 0) {
          groupMap.delete(k);
        }
      }

      // 2. Tạo index của dữ liệu hiện tại: gom theo khóa 4 thành phần (PO | Item | WH | Mode) để cộng tổng Qty (SS + Shipped + Cancelled)
      const sysByKey = new Map<string, SummaryRecordLite>();
      const sysByPo = new Map<string, SummaryRecordLite[]>();
      const sysGroups = new Map<string, { rows: SummaryRecordLite[]; totalQty: number }>();

      for (const r of records) {
        const poNorm = normText(r.customer_po_number);
        if (poNorm) {
          const list = sysByPo.get(poNorm) ?? [];
          list.push(r);
          sysByPo.set(poNorm, list);
        }
        const k4 = [
          normText(r.customer_po_number),
          normText(r.buyer_item_number),
          normText(r.warehouse_code),
          normText(r.shipment_method),
        ].join('|');
        const g = sysGroups.get(k4) ?? { rows: [], totalQty: 0 };
        g.rows.push(r);
        g.totalQty += Number(r.quantity_prs ?? 0);
        sysGroups.set(k4, g);
      }

      for (const g of sysGroups.values()) {
        // Ưu tiên dòng đang mở (không phải Shipped / Cancelled) làm đại diện để so sánh & cập nhật giá
        const activeRow =
          g.rows.find((r) => {
            const s = String(r.old_swed ?? '').trim().toLowerCase();
            return s !== 'shipped' && s !== 'cancelled';
          }) ?? g.rows[0];

        const kSum = makeKey(
          activeRow.customer_po_number,
          activeRow.buyer_item_number,
          activeRow.warehouse_code,
          activeRow.shipment_method,
          g.totalQty
        );
        if (kSum && !sysByKey.has(kSum)) {
          sysByKey.set(kSum, activeRow);
        }

        // Giữ thêm key từng dòng lẻ để tương thích trường hợp khớp 1-1
        for (const r of g.rows) {
          const kSingle = makeKey(
            r.customer_po_number,
            r.buyer_item_number,
            r.warehouse_code,
            r.shipment_method,
            Number(r.quantity_prs ?? 0)
          );
          if (kSingle && !sysByKey.has(kSingle)) {
            sysByKey.set(kSingle, r);
          }
        }
      }

      // 3. Đối chiếu Diff
      const nextDiffs: DiffItem[] = [];
      const nextUnmatched: UnmatchedItem[] = [];

      for (const g of groupMap.values()) {
        const fullKey = makeKey(g.customerPo, g.buyerItem, g.warehouse, g.shipmentMethod, g.qty);
        const multiPriceWarning = g.prices.length > 1;
        const emptyPriceWarning = g.prices.length === 0;
        const newPrice = g.prices.length === 1 ? g.prices[0] : null;
        const newDest = g.dests[0] ?? '';

        const matched = sysByKey.get(fullKey);
        if (!matched) {
          const samePoRows = sysByPo.get(normText(g.customerPo)) ?? [];
          let reason = 'Chưa có PO này';
          if (samePoRows.length > 0) {
            const sameItem = samePoRows.filter((r) => normText(r.buyer_item_number) === normText(g.buyerItem));
            if (sameItem.length === 0) {
              reason = `Lệch Item (HT: ${[...new Set(samePoRows.map((r) => r.buyer_item_number))].join(', ')})`;
            } else {
              const sameWh = sameItem.filter((r) => normText(r.warehouse_code) === normText(g.warehouse));
              if (sameWh.length === 0) {
                reason = `Lệch WH (HT: ${[...new Set(sameItem.map((r) => r.warehouse_code))].join(', ')})`;
              } else {
                const sameMode = sameWh.filter((r) => normText(r.shipment_method) === normText(g.shipmentMethod));
                if (sameMode.length === 0) {
                  reason = `Lệch Mode (HT: ${[...new Set(sameWh.map((r) => r.shipment_method))].join(', ')})`;
                } else {
                  reason = `Lệch Qty (HT: ${sameMode.map((r) => Number(r.quantity_prs ?? 0)).join(', ')})`;
                }
              }
            }
          }
          nextUnmatched.push({
            key: fullKey,
            customerPo: g.customerPo,
            buyerItem: g.buyerItem,
            warehouse: g.warehouse,
            shipmentMethod: g.shipmentMethod,
            qty: g.qty,
            newPrice,
            newDest,
            multiPriceWarning,
            reason,
          });
          continue;
        }

        const oldPrice =
          matched.unit_price_usd !== null && matched.unit_price_usd !== undefined && !Number.isNaN(Number(matched.unit_price_usd))
            ? Math.round(Number(matched.unit_price_usd) * 10000) / 10000
            : null;
        const oldDest = String(matched.final_destination_nxs ?? '').trim();

        const normalizedNewPrice = newPrice ?? 0; const normalizedOldPrice = oldPrice ?? 0; const priceChanged = !multiPriceWarning && normalizedNewPrice !== normalizedOldPrice;
        const destChanged = Boolean(newDest) && newDest !== oldDest;
        const oldMode = String(matched.shipment_method ?? '').trim();
        const modeChanged = Boolean(g.shipmentMethod) && normText(oldMode) !== normText(g.shipmentMethod);

        if (priceChanged || destChanged || modeChanged || multiPriceWarning) {
          nextDiffs.push({
            key: fullKey,
            factoryPo: matched.factory_po_number,
            customerPo: g.customerPo,
            buyerItem: g.buyerItem,
            warehouse: g.warehouse,
            shipmentMethod: g.shipmentMethod,
            qty: g.qty,
            oldPrice,
            newPrice,
            oldDest,
            newDest,
            priceChanged,
            destChanged,
            oldMode,
            modeChanged,
            multiPriceWarning,
            emptyPriceWarning,
            allPrices: g.prices,
            selected: (priceChanged || destChanged || modeChanged) && !multiPriceWarning,
          });
        }
      }

      setDiffs(nextDiffs);
      setUnmatched(nextUnmatched);
      setActiveTab('diff');
      setOpen(true);
    } catch (err) {
      console.error(err);
      alert('Không đọc được file Excel. Vui lòng kiểm tra lại định dạng sheet Result Set.');
    } finally {
      e.target.value = '';
    }
  };

  const toggleAll = (checked: boolean) => {
    setDiffs((prev) =>
      prev.map((d) => ({
        ...d,
        selected: d.multiPriceWarning ? false : checked && (d.priceChanged || d.destChanged || Boolean(d.modeChanged)),
      }))
    );
  };

  const handleApplyUpdates = async () => {
    const selectedItems = diffs.filter((d) => d.selected && !d.multiPriceWarning);
    if (selectedItems.length === 0) return;

    setSaving(true);
    setStatusMsg('');
    const applied: Array<{ factory_po_number: string; unit_price_usd?: number | null; final_destination_nxs?: string }> = [];
    let failCount = 0;

    for (const item of selectedItems) {
      const payload: Record<string, unknown> = { ...(item.modeChanged && item.shipmentMethod ? { shipment_method: item.shipmentMethod } : {}),};
      if (item.priceChanged) payload.unit_price_usd = item.newPrice;
      if (item.destChanged) payload.final_destination_nxs = item.newDest;

      const { error } = await supabase
        .from('shipping_summary')
        .update(payload)
        .eq('factory_po_number', item.factoryPo);

      if (error) {
        failCount++;
        console.error('Update error', item.factoryPo, error);
      } else {
        applied.push({
          factory_po_number: item.factoryPo,
          ...(item.priceChanged ? { unit_price_usd: item.newPrice } : {}),
          ...(item.destChanged ? { final_destination_nxs: item.newDest } : {}),
        });
      }
    }

    if (applied.length > 0) {
      onUpdated(applied);
    }
    setSaving(false);
    setStatusMsg(`Đã cập nhật ${applied.length} FPO${failCount > 0 ? ` (lỗi ${failCount})` : ''}.`);
    if (failCount === 0) {
      setTimeout(() => setOpen(false), 1200);
    }
  };

  const selectedCount = diffs.filter((d) => d.selected && !d.multiPriceWarning).length;

  return (
    <>
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls"
        className="hidden"
        onChange={handleFileChange}
      />
      <button
        type="button"
        onClick={() => fileInputRef.current?.click()}
        className="inline-flex items-center gap-1.5 px-3.5 py-2 text-sm font-medium rounded-lg bg-slate-700 text-white shadow-sm hover:bg-slate-800 transition-colors whitespace-nowrap"
      >
        <Upload className="w-4 h-4" />
        Import Nexus Details
      </button>

      {open && (
        <div onKeyDown={(e) => e.stopPropagation()} onCopy={(e) => e.stopPropagation()} className="fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4">
          <div className="bg-white rounded-lg shadow-xl w-full max-w-6xl max-h-[85vh] flex flex-col">
            <div className="px-4 py-3 border-b flex items-center justify-between">
              <div>
                <h2 className="text-sm font-semibold text-gray-900">
                  Đối chiếu Giá (Confirmed Price) &amp; Final destination_Nxs
                </h2>
                <p className="text-xs text-gray-500">
                  File: {fileName} • Khóa: PO # | Buyer Item # | Warehouse | Shipment Method | Total Qty
                </p>
              </div>
              <button
                type="button"
                onClick={() => setOpen(false)}
                className="text-gray-400 hover:text-gray-700 text-lg leading-none px-2"
              >
                ×
              </button>
            </div>

            <div className="px-4 py-2 border-b flex items-center gap-2 bg-gray-50">
              <button
                type="button"
                onClick={() => setActiveTab('diff')}
                className={`px-3 py-1 text-xs rounded font-medium ${
                  activeTab === 'diff' ? 'bg-indigo-600 text-white' : 'bg-white border text-gray-700'
                }`}
              >
                Thay đổi / Cảnh báo ({diffs.length})
              </button>
              <button
                type="button"
                onClick={() => setActiveTab('unmatched')}
                className={`px-3 py-1 text-xs rounded font-medium ${
                  activeTab === 'unmatched' ? 'bg-amber-600 text-white' : 'bg-white border text-gray-700'
                }`}
              >
                Không khớp FPO ({unmatched.length})
              </button>
              {statusMsg && <span className="ml-auto text-xs font-medium text-green-700">{statusMsg}</span>}
            </div>

            <div className="overflow-auto flex-1 p-4">
              {activeTab === 'diff' ? (
                diffs.length === 0 ? (
                  <p className="text-xs text-gray-500 py-8 text-center">
                    Tất cả các FPO khớp key đều đã đồng bộ Giá và Final destination_Nxs.
                  </p>
                ) : (
                  <table className="w-full text-xs border-collapse">
                    <thead>
                      <tr className="bg-gray-100 text-left">
                        <th className="p-2 border w-8 text-center">
                          <input
                            type="checkbox"
                            checked={selectedCount > 0 && selectedCount === diffs.filter((d) => !d.multiPriceWarning && (d.priceChanged || d.destChanged)).length}
                            onChange={(e) => toggleAll(e.target.checked)}
                          />
                        </th>
                        <th className="p-2 border">Factory PO</th>
                        <th className="p-2 border">PO # / Item</th>
                        <th className="p-2 border">Warehouse / Mode</th>
                        <th className="p-2 border text-right">Qty</th>
                        <th className="p-2 border">Confirmed Price (Cũ → Mới)</th>
                        <th className="p-2 border">Final destination_Nxs (Cũ → Mới)</th>
                        <th className="p-2 border">Lưu ý</th>
                      </tr>
                    </thead>
                    <tbody>
                      {diffs.map((d) => (
                        <tr key={d.key} className="hover:bg-gray-50">
                          <td className="p-2 border text-center">
                            <input
                              type="checkbox"
                              disabled={d.multiPriceWarning || (!d.priceChanged && !d.destChanged)}
                              checked={d.selected}
                              onChange={(e) =>
                                setDiffs((prev) =>
                                  prev.map((x) => (x.key === d.key ? { ...x, selected: e.target.checked } : x))
                                )
                              }
                            />
                          </td>
                          <td className="p-2 border font-medium whitespace-nowrap">{d.factoryPo}</td>
                          <td className="p-2 border whitespace-nowrap">
                            <div>{d.customerPo}</div>
                            <div className="text-gray-500">{d.buyerItem}</div>
                          </td>
                          <td className="p-2 border whitespace-nowrap">
                            <div>{d.warehouse}</div>
                            <div className="text-gray-500">{d.shipmentMethod}</div>
                          </td>
                          <td className="p-2 border text-right">{d.qty.toLocaleString()}</td>
                          <td className="p-2 border whitespace-nowrap">
                            {d.priceChanged ? (
                              <span>
                                <span className="text-gray-400 line-through">{d.oldPrice ?? '—'}</span>
                                {' → '}
                                <span className="font-semibold text-indigo-700">{d.newPrice ?? '(trống)'}</span>
                              </span>
                            ) : (
                              <span className="text-gray-500">{d.oldPrice ?? '—'}</span>
                            )}
                          </td>
                          <td className="p-2 border min-w-[220px]">
                            {d.destChanged ? (
                              <div className="space-y-0.5">
                                <div className="text-gray-400 line-through">{d.oldDest || '—'}</div>
                                <div className="font-semibold text-emerald-700">{d.newDest}</div>
                              </div>
                            ) : (
                              <span className="text-gray-500">{d.oldDest || '—'}</span>
                            )}
                          </td>
                          <td className="p-2 border">
                            {d.multiPriceWarning && (
                              <span className="inline-block px-1.5 py-0.5 rounded bg-red-100 text-red-700 font-medium">
                                Nhiều giá: {d.allPrices.join(', ')}
                              </span>
                            )}
                            {d.emptyPriceWarning && !d.multiPriceWarning && (
                              <span className="inline-block px-1.5 py-0.5 rounded bg-amber-100 text-amber-800">
                                Confirmed Price trống
                              </span>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )
              ) : (
                unmatched.length === 0 ? (
                  <p className="text-xs text-gray-500 py-8 text-center">Tất cả nhóm trong file đều khớp với FPO hiện có.</p>
                ) : (
                  <table className="w-full text-xs border-collapse">
                    <thead>
                      <tr className="bg-gray-100 text-left">
                        <th className="p-2 border">PO #</th>
                        <th className="p-2 border">Buyer Item #</th>
                        <th className="p-2 border">Warehouse</th>
                        <th className="p-2 border">Shipment Method</th>
                        <th className="p-2 border text-right">Total Qty</th>
                        <th className="p-2 border text-right">Confirmed Price</th>
                        <th className="p-2 border">Final Destination</th>
                        <th className="p-2 border">Lý do không khớp</th>
                      </tr>
                    </thead>
                    <tbody>
                      {unmatched.map((u) => (
                        <tr key={u.key} className="hover:bg-gray-50">
                          <td className="p-2 border whitespace-nowrap">{u.customerPo}</td>
                          <td className="p-2 border whitespace-nowrap">{u.buyerItem}</td>
                          <td className="p-2 border whitespace-nowrap">{u.warehouse}</td>
                          <td className="p-2 border whitespace-nowrap">{u.shipmentMethod}</td>
                          <td className="p-2 border text-right">{u.qty.toLocaleString()}</td>
                          <td className="p-2 border text-right">{u.newPrice ?? '—'}</td>
                          <td className="p-2 border">{u.newDest || '—'}</td>
                          <td className="p-2 border text-amber-800 font-medium whitespace-nowrap">{u.reason}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )
              )}
            </div>

            <div className="px-4 py-3 border-t flex items-center justify-end gap-2 bg-gray-50">
              <button
                type="button"
                onClick={() => setOpen(false)}
                className="px-3 py-1.5 text-xs rounded border bg-white text-gray-700 hover:bg-gray-100"
              >
                Đóng
              </button>
              {activeTab === 'diff' && (
                <button
                  type="button"
                  disabled={saving || selectedCount === 0}
                  onClick={handleApplyUpdates}
                  className="px-3 py-1.5 text-xs rounded bg-indigo-600 text-white font-medium hover:bg-indigo-700 disabled:opacity-50"
                >
                  {saving ? 'Đang cập nhật...' : `Cập nhật ${selectedCount} dòng đã chọn`}
                </button>
              )}
            </div>
          </div>
        </div>
      )}
    </>
  );
}
