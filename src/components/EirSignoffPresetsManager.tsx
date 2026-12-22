'use client';

import React, { useEffect, useState } from 'react';
import { supabase } from '@/lib/supabase';
import { Plus, Trash2, CheckCircle2, XCircle, Loader2, Users } from 'lucide-react';

type RoleGroup = 'inspector' | 'warehouse' | 'security';

interface PresetRow {
  id: string;
  role_group: RoleGroup;
  name: string;
  position: string;
  is_active: boolean;
  sort_order: number;
}

const GROUP_LABELS: Record<RoleGroup, string> = {
  inspector: 'Inspector (Người kiểm tra)',
  warehouse: 'Warehouse (Kho thành phẩm)',
  security: 'Security (An ninh / Bảo vệ)',
};

export default function EirSignoffPresetsManager() {
  const [rows, setRows] = useState<PresetRow[]>([]);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [roleGroup, setRoleGroup] = useState<RoleGroup>('inspector');
  const [name, setName] = useState('');
  const [position, setPosition] = useState('');
  const [msg, setMsg] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  const loadRows = async () => {
    setLoading(true);
    const { data, error } = await supabase
      .from('eir_signoff_presets')
      .select('*')
      .order('role_group', { ascending: true })
      .order('sort_order', { ascending: true })
      .order('created_at', { ascending: true });
    if (error) {
      setMsg({ type: 'err', text: `Lỗi tải danh sách: ${error.message}` });
    } else {
      setRows((data || []) as PresetRow[]);
    }
    setLoading(false);
  };

  useEffect(() => {
    loadRows();
  }, []);

  const handleAdd = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!name.trim()) return;
    setSaving(true);
    setMsg(null);
    const { error } = await supabase.from('eir_signoff_presets').insert({
      role_group: roleGroup,
      name: name.trim(),
      position: position.trim(),
      is_active: true,
      sort_order: rows.filter((r) => r.role_group === roleGroup).length,
    });
    if (error) {
      setMsg({ type: 'err', text: `Không thể thêm: ${error.message}` });
    } else {
      setName('');
      setPosition('');
      setMsg({ type: 'ok', text: 'Đã thêm nhân sự ký xác nhận EIR.' });
      await loadRows();
    }
    setSaving(false);
  };

  const handleToggleActive = async (row: PresetRow) => {
    const { error } = await supabase
      .from('eir_signoff_presets')
      .update({ is_active: !row.is_active })
      .eq('id', row.id);
    if (error) {
      setMsg({ type: 'err', text: error.message });
    } else {
      setRows((prev) =>
        prev.map((r) => (r.id === row.id ? { ...r, is_active: !r.is_active } : r))
      );
    }
  };

  const handleDelete = async (row: PresetRow) => {
    if (!confirm(`Xóa "${row.name}" khỏi danh sách ${GROUP_LABELS[row.role_group]}?`)) return;
    const { error } = await supabase.from('eir_signoff_presets').delete().eq('id', row.id);
    if (error) {
      setMsg({ type: 'err', text: error.message });
    } else {
      setRows((prev) => prev.filter((r) => r.id !== row.id));
    }
  };

  return (
    <div className="max-w-7xl mx-auto px-4 md:px-6 pb-8"><div className="mt-6 bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
      <div className="px-5 py-4 border-b border-slate-200 flex items-center gap-2 bg-slate-50">
        <Users className="w-4 h-4 text-blue-700" />
        <div>
          <h2 className="text-sm font-bold text-slate-900">
            Danh sách ký xác nhận EIR (Sign-off Presets)
          </h2>
          <p className="text-xs text-slate-500">
            Quản lý tên & chức vụ cho 3 cột Inspector / Warehouse / Security trong báo cáo EIR
          </p>
        </div>
      </div>

      <div className="p-5 space-y-4">
        {msg && (
          <div
            className={`text-xs px-3 py-2 rounded-lg border ${
              msg.type === 'ok'
                ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
                : 'bg-rose-50 border-rose-200 text-rose-700'
            }`}
          >
            {msg.text}
          </div>
        )}

        <form onSubmit={handleAdd} className="grid grid-cols-1 md:grid-cols-12 gap-2">
          <select
            value={roleGroup}
            onChange={(e) => setRoleGroup(e.target.value as RoleGroup)}
            className="md:col-span-3 px-3 py-2 text-xs border border-slate-300 rounded-lg bg-white"
          >
            <option value="inspector">Inspector (Người kiểm tra)</option>
            <option value="warehouse">Warehouse (Kho thành phẩm)</option>
            <option value="security">Security (An ninh / Bảo vệ)</option>
          </select>
          <input
            type="text"
            value={name}
            onChange={(e) => setName(e.target.value)}
            placeholder="Họ và tên (VD: Nguyễn Văn A)"
            className="md:col-span-4 px-3 py-2 text-xs border border-slate-300 rounded-lg"
            required
          />
          <input
            type="text"
            value={position}
            onChange={(e) => setPosition(e.target.value)}
            placeholder="Chức vụ (VD: QA / Inspector)"
            className="md:col-span-3 px-3 py-2 text-xs border border-slate-300 rounded-lg"
          />
          <button
            type="submit"
            disabled={saving}
            className="md:col-span-2 inline-flex items-center justify-center gap-1 px-3 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 text-white text-xs font-semibold disabled:opacity-60"
          >
            {saving ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Plus className="w-3.5 h-3.5" />}
            Thêm
          </button>
        </form>

        {loading ? (
          <div className="text-xs text-slate-500 py-4">Đang tải danh sách...</div>
        ) : (
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
            {(['inspector', 'warehouse', 'security'] as RoleGroup[]).map((grp) => {
              const list = rows.filter((r) => r.role_group === grp);
              return (
                <div key={grp} className="border border-slate-200 rounded-lg overflow-hidden">
                  <div className="bg-blue-900 text-white px-3 py-2 text-xs font-semibold">
                    {GROUP_LABELS[grp]} ({list.length})
                  </div>
                  <div className="divide-y divide-slate-200 max-h-64 overflow-y-auto">
                    {list.length === 0 ? (
                      <div className="p-3 text-xs text-slate-400 italic">Chưa có nhân sự</div>
                    ) : (
                      list.map((row) => (
                        <div key={row.id} className="p-2.5 flex items-center justify-between gap-2 text-xs">
                          <div className={row.is_active ? '' : 'opacity-45 line-through'}>
                            <div className="font-semibold text-slate-800">{row.name}</div>
                            <div className="text-[11px] text-slate-500">{row.position || '—'}</div>
                          </div>
                          <div className="flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => handleToggleActive(row)}
                              title={row.is_active ? 'Tạm ẩn' : 'Kích hoạt lại'}
                              className="p-1 rounded hover:bg-slate-100"
                            >
                              {row.is_active ? (
                                <CheckCircle2 className="w-4 h-4 text-emerald-600" />
                              ) : (
                                <XCircle className="w-4 h-4 text-slate-400" />
                              )}
                            </button>
                            <button
                              type="button"
                              onClick={() => handleDelete(row)}
                              title="Xóa"
                              className="p-1 rounded hover:bg-rose-50 text-rose-600"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </div>
                        </div>
                      ))
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
    </div>
  );
}
