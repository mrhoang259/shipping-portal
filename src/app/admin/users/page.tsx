'use client';

import { useEffect, useState, useCallback } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabase';
import { useAuth } from '@/components/AuthProvider';
import {
  PERMISSION_MODULES,
  ACTION_LABELS,
  type Department,
  type ModuleKey,
  type PermissionAction,
  type PermissionsMap,
  type UserProfile,
} from '@/lib/permissions';

export default function AdminUsersPage() {
  const router = useRouter();
  const { profile: currentProfile, loading: authLoading, hasPermission, isAdmin, signOut } = useAuth();
  const [tab, setTab] = useState<'users' | 'departments'>('users');
  const [users, setUsers] = useState<UserProfile[]>([]);
  const [departments, setDepartments] = useState<Department[]>([]);
  const [selectedUser, setSelectedUser] = useState<UserProfile | null>(null);
  const [selectedDept, setSelectedDept] = useState<Department | null>(null);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [message, setMessage] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);
  const [showCreateModal, setShowCreateModal] = useState(false);
  const [creatingUser, setCreatingUser] = useState(false);
  const [newEmail, setNewEmail] = useState('');
  const [newPassword, setNewPassword] = useState('');
  const [newFullName, setNewFullName] = useState('');
  const [newDeptCode, setNewDeptCode] = useState('');

  const canManage = isAdmin || hasPermission('admin_users', 'view');

  const fetchData = useCallback(async () => {
    setLoading(true);
    const [{ data: uData }, { data: dData }] = await Promise.all([
      supabase.from('user_profiles').select('*').order('created_at', { ascending: false }),
      supabase.from('departments').select('*').order('name'),
    ]);
    setUsers((uData as UserProfile[]) || []);
    setDepartments((dData as Department[]) || []);
    setLoading(false);
  }, []);

  useEffect(() => {
    if (authLoading) return;
    if (canManage) {
      fetchData();
    } else {
      setLoading(false);
    }
  }, [authLoading, canManage, fetchData]);

  const togglePermission = (
    current: PermissionsMap,
    mod: ModuleKey,
    act: PermissionAction
  ): PermissionsMap => {
    const nextMod = { ...(current[mod] || {}) };
    nextMod[act] = !nextMod[act];
    return { ...current, [mod]: nextMod };
  };

  const handleSaveUser = async () => {
    if (!selectedUser) return;
    setSaving(true);
    setMessage(null);
    const { error } = await supabase
      .from('user_profiles')
      .update({
        full_name: selectedUser.full_name,
        department_code: selectedUser.department_code,
        is_active: selectedUser.is_active,
        permissions: selectedUser.permissions,
        updated_at: new Date().toISOString(),
      })
      .eq('id', selectedUser.id);

    setSaving(false);
    if (error) {
      setMessage({ type: 'err', text: `Lỗi lưu user: ${error.message}` });
      return;
    }
    setMessage({ type: 'ok', text: `Đã lưu phân quyền cho ${selectedUser.email}` });
    await fetchData();
  };

  const handleApplyDeptTemplateToUser = (deptCode: string) => {
    if (!selectedUser) return;
    const dept = departments.find((d) => d.code === deptCode);
    setSelectedUser({
      ...selectedUser,
      department_code: deptCode,
      permissions: dept ? JSON.parse(JSON.stringify(dept.default_permissions)) : selectedUser.permissions,
    });
  };

  const handleSaveDepartment = async () => {
    if (!selectedDept) return;
    setSaving(true);
    setMessage(null);
    const { error } = await supabase
      .from('departments')
      .update({
        name: selectedDept.name,
        description: selectedDept.description,
        default_permissions: selectedDept.default_permissions,
      })
      .eq('code', selectedDept.code);

    setSaving(false);
    if (error) {
      setMessage({ type: 'err', text: `Lỗi lưu phòng ban: ${error.message}` });
      return;
    }
    setMessage({ type: 'ok', text: `Đã cập nhật mẫu quyền cho phòng ${selectedDept.name}` });
    await fetchData();
  };

  const handleCreateUser = async (e: React.FormEvent) => {
    e.preventDefault();
    setCreatingUser(true);
    setMessage(null);
    try {
      const { data: sessData } = await supabase.auth.getSession();
      const accessToken = sessData?.session?.access_token;
      if (!accessToken) {
        setMessage({ type: 'err', text: 'Không tìm thấy phiên đăng nhập. Hãy đăng nhập lại.' });
        setCreatingUser(false);
        return;
      }
      const res = await fetch('/api/admin/create-user', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${accessToken}`,
        },
        body: JSON.stringify({
          email: newEmail.trim(),
          password: newPassword,
          full_name: newFullName.trim(),
          department_code: newDeptCode || null,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        setMessage({ type: 'err', text: data?.error || 'Tạo user thất bại.' });
        setCreatingUser(false);
        return;
      }
      const createdEmail = newEmail.trim().toLowerCase();
      setNewEmail('');
      setNewPassword('');
      setNewFullName('');
      setNewDeptCode('');
      setShowCreateModal(false);
      setCreatingUser(false);
      setMessage({ type: 'ok', text: `Đã tạo tài khoản ${createdEmail}` });
      await fetchData();
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : 'Lỗi kết nối khi tạo user.';
      setMessage({ type: 'err', text: msg });
      setCreatingUser(false);
    }
  };
  if (authLoading || loading) {
    return <div className="p-8 text-sm text-slate-500">Đang tải dữ liệu phân quyền...</div>;
  }

  if (!canManage) {
    return (
      <div className="p-8 max-w-lg mx-auto text-center space-y-3">
        <h1 className="text-lg font-bold text-red-600">Không có quyền truy cập</h1>
        <p className="text-sm text-slate-600">Chỉ Admin hoặc tài khoản được cấp quyền Quản lý User mới vào được trang này.</p>
        <button onClick={() => router.push('/')} className="px-4 py-2 text-sm bg-blue-600 text-white rounded-lg">
          Về trang chủ
        </button>
      </div>
    );
  }

  const renderMatrix = (
    perms: PermissionsMap,
    onToggle: (mod: ModuleKey, act: PermissionAction) => void
  ) => (
    <div className="overflow-x-auto border border-slate-200 rounded-lg">
      <table className="w-full text-xs">
        <thead className="bg-slate-50 text-slate-700 border-b">
          <tr>
            <th className="p-2.5 text-left font-semibold">Chức năng / Module</th>
            {(['view', 'create', 'edit', 'delete', 'lock', 'export'] as PermissionAction[]).map((a) => (
              <th key={a} className="p-2.5 text-center font-semibold">{ACTION_LABELS[a]}</th>
            ))}
          </tr>
        </thead>
        <tbody className="divide-y divide-slate-100">
          {PERMISSION_MODULES.map((m) => (
            <tr key={m.key} className="hover:bg-slate-50/70">
              <td className="p-2.5 font-medium text-slate-800">{m.label}</td>
              {(['view', 'create', 'edit', 'delete', 'lock', 'export'] as PermissionAction[]).map((a) => {
                const supported = m.actions.includes(a);
                const checked = Boolean(perms?.[m.key]?.[a]);
                return (
                  <td key={a} className="p-2.5 text-center">
                    {supported ? (
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => onToggle(m.key, a)}
                        className="h-4 w-4 accent-blue-600 cursor-pointer"
                      />
                    ) : (
                      <span className="text-slate-300">—</span>
                    )}
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );

  return (
    <div className="min-h-screen bg-slate-50 p-4 md:p-6">
      <div className="max-w-6xl mx-auto space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-3 bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
          <div>
            <h1 className="text-lg font-bold text-slate-800">Quản trị User & Phân quyền</h1>
            <p className="text-xs text-slate-500">
              Đang đăng nhập: <b>{currentProfile?.email}</b> ({currentProfile?.department_code})
            </p>
          </div>
          <div className="flex items-center gap-2">
            <button onClick={() => router.push('/')} className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg hover:bg-slate-50">
              ← Trang chủ
            </button>
            <button onClick={signOut} className="px-3 py-1.5 text-xs bg-slate-800 text-white rounded-lg hover:bg-slate-700">
              Đăng xuất
            </button>
          </div>
        </div>

        {message && (
          <div className={`px-4 py-2.5 rounded-lg text-xs border ${message.type === 'ok' ? 'bg-emerald-50 border-emerald-200 text-emerald-700' : 'bg-red-50 border-red-200 text-red-700'}`}>
            {message.text}
          
      {showCreateModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-md p-5 space-y-4">
            <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
              <h2 className="text-sm font-bold text-slate-800">Tạo tài khoản User mới</h2>
              <button type="button" onClick={() => setShowCreateModal(false)} className="text-xs text-slate-400 hover:text-slate-700">Đóng</button>
            </div>
            <form onSubmit={handleCreateUser} className="space-y-3 text-xs">
              <div>
                <label className="block font-medium text-slate-700 mb-1">Email *</label>
                <input type="email" required value={newEmail} onChange={(e) => setNewEmail(e.target.value)} placeholder="ten.nhanvien@company.com" className="w-full border border-slate-300 rounded-lg px-3 py-1.5 focus:border-blue-500 focus:outline-none" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Mật khẩu (tối thiểu 6 ký tự) *</label>
                <input type="password" required minLength={6} value={newPassword} onChange={(e) => setNewPassword(e.target.value)} placeholder="••••••••" className="w-full border border-slate-300 rounded-lg px-3 py-1.5 focus:border-blue-500 focus:outline-none" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Họ và tên</label>
                <input type="text" value={newFullName} onChange={(e) => setNewFullName(e.target.value)} placeholder="Nguyễn Văn A" className="w-full border border-slate-300 rounded-lg px-3 py-1.5 focus:border-blue-500 focus:outline-none" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Phòng ban (tự áp mẫu quyền)</label>
                <select value={newDeptCode} onChange={(e) => setNewDeptCode(e.target.value)} className="w-full border border-slate-300 rounded-lg px-3 py-1.5 bg-white focus:border-blue-500 focus:outline-none">
                  <option value="">-- Không gán phòng ban --</option>
                  {departments.map((d) => (
                    <option key={d.code} value={d.code}>{d.name} ({d.code})</option>
                  ))}
                </select>
              </div>
              <div className="flex justify-end gap-2 pt-2">
                <button type="button" onClick={() => setShowCreateModal(false)} className="px-3.5 py-1.5 rounded-lg border border-slate-200 text-slate-700 hover:bg-slate-50">Hủy</button>
                <button type="submit" disabled={creatingUser} className="px-4 py-1.5 rounded-lg bg-blue-600 text-white font-semibold hover:bg-blue-700 disabled:opacity-60">{creatingUser ? 'Đang tạo...' : 'Tạo tài khoản'}</button>
              </div>
            </form>
          </div>
        </div>
      )}
</div>
        )}

        <div className="flex gap-2">
          <button
            onClick={() => setTab('users')}
            className={`px-4 py-2 text-xs font-medium rounded-lg ${tab === 'users' ? 'bg-blue-600 text-white' : 'bg-white border border-slate-200 text-slate-700'}`}
          >
            Quản lý User ({users.length})
          </button>
          <button
            onClick={() => setTab('departments')}
            className={`px-4 py-2 text-xs font-medium rounded-lg ${tab === 'departments' ? 'bg-blue-600 text-white' : 'bg-white border border-slate-200 text-slate-700'}`}
          >
            Mẫu quyền Phòng ban ({departments.length})
          </button>
          <button type="button" onClick={() => { setMessage(null); if (!newDeptCode && departments.length > 0) setNewDeptCode(departments[0].code); setShowCreateModal(true); }} className="px-4 py-2 text-xs font-semibold rounded-lg bg-emerald-600 text-white hover:bg-emerald-700">+ Tạo User mới</button>
        </div>

        {tab === 'users' ? (
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
            <div className="lg:col-span-5 bg-white rounded-xl border border-slate-200 p-4 space-y-2">
              <div className="flex justify-between items-center mb-2">
                <h2 className="text-sm font-semibold text-slate-800">Danh sách tài khoản</h2>
                <span className="text-[11px] text-slate-400">Chọn để phân quyền</span>
              </div>
              {users.map((u) => (
                <button
                  key={u.id}
                  onClick={() => setSelectedUser(JSON.parse(JSON.stringify(u)))}
                  className={`w-full text-left p-3 rounded-lg border transition ${
                    selectedUser?.id === u.id ? 'border-blue-500 bg-blue-50/60' : 'border-slate-200 hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-semibold text-slate-800">{u.full_name || u.email}</span>
                    <span className={`text-[10px] px-2 py-0.5 rounded-full ${u.is_active ? 'bg-emerald-100 text-emerald-700' : 'bg-red-100 text-red-700'}`}>
                      {u.is_active ? 'Hoạt động' : 'Đã khóa'}
                    </span>
                  </div>
                  <div className="text-[11px] text-slate-500 mt-0.5">{u.email}</div>
                  <div className="text-[10px] text-blue-600 font-medium mt-1">Phòng ban: {u.department_code}</div>
                </button>
              ))}
            </div>

            <div className="lg:col-span-7 bg-white rounded-xl border border-slate-200 p-4">
              {!selectedUser ? (
                <div className="text-center text-xs text-slate-400 py-16">
                  Chọn một tài khoản bên trái để chỉnh phòng ban và tick quyền chi tiết.
                </div>
              ) : (
                <div className="space-y-4">
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Họ tên</label>
                      <input
                        value={selectedUser.full_name}
                        onChange={(e) => setSelectedUser({ ...selectedUser, full_name: e.target.value })}
                        className="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 text-xs"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-medium text-slate-600 mb-1">Phòng ban (tự nạp mẫu quyền)</label>
                      <select
                        value={selectedUser.department_code}
                        onChange={(e) => handleApplyDeptTemplateToUser(e.target.value)}
                        className="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 text-xs bg-white"
                      >
                        {departments.map((d) => (
                          <option key={d.code} value={d.code}>{d.name}</option>
                        ))}
                      </select>
                    </div>
                  </div>

                  <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={selectedUser.is_active}
                      onChange={(e) => setSelectedUser({ ...selectedUser, is_active: e.target.checked })}
                      className="h-4 w-4 accent-emerald-600"
                    />
                    Tài khoản đang hoạt động (bỏ tick để khóa tạm thời)
                  </label>

                  <div>
                    <h3 className="text-xs font-semibold text-slate-700 mb-2">Ma trận quyền riêng của tài khoản</h3>
                    {renderMatrix(selectedUser.permissions || {}, (mod, act) =>
                      setSelectedUser({
                        ...selectedUser,
                        permissions: togglePermission(selectedUser.permissions || {}, mod, act),
                      })
                    )}
                  </div>

                  <div className="flex justify-end">
                    <button
                      onClick={handleSaveUser}
                      disabled={saving}
                      className="px-4 py-2 text-xs font-medium bg-blue-600 hover:bg-blue-700 disabled:bg-blue-400 text-white rounded-lg"
                    >
                      {saving ? 'Đang lưu...' : 'Lưu phân quyền User'}
                    </button>
                  </div>
                </div>
              )}
            </div>
          </div>
        ) : (
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
            <div className="lg:col-span-4 bg-white rounded-xl border border-slate-200 p-4 space-y-2">
              <h2 className="text-sm font-semibold text-slate-800 mb-2">Danh sách Phòng ban</h2>
              {departments.map((d) => (
                <button
                  key={d.code}
                  onClick={() => setSelectedDept(JSON.parse(JSON.stringify(d)))}
                  className={`w-full text-left p-3 rounded-lg border transition ${
                    selectedDept?.code === d.code ? 'border-blue-500 bg-blue-50/60' : 'border-slate-200 hover:bg-slate-50'
                  }`}
                >
                  <div className="text-xs font-semibold text-slate-800">{d.name}</div>
                  <div className="text-[11px] text-slate-500 mt-0.5">{d.description}</div>
                </button>
              ))}
            </div>

            <div className="lg:col-span-8 bg-white rounded-xl border border-slate-200 p-4">
              {!selectedDept ? (
                <div className="text-center text-xs text-slate-400 py-16">
                  Chọn một phòng ban bên trái để chỉnh bộ quyền mặc định.
                </div>
              ) : (
                <div className="space-y-4">
                  <div>
                    <h3 className="text-sm font-bold text-slate-800">Mẫu quyền mặc định: {selectedDept.name}</h3>
                    <p className="text-[11px] text-slate-500">Khi gán phòng ban này cho User mới, các ô dưới đây sẽ tự động được tick sẵn.</p>
                  </div>

                  {renderMatrix(selectedDept.default_permissions || {}, (mod, act) =>
                    setSelectedDept({
                      ...selectedDept,
                      default_permissions: togglePermission(selectedDept.default_permissions || {}, mod, act),
                    })
                  )}

                  <div className="flex justify-end">
                    <button
                      onClick={handleSaveDepartment}
                      disabled={saving}
                      className="px-4 py-2 text-xs font-medium bg-blue-600 hover:bg-blue-700 disabled:bg-blue-400 text-white rounded-lg"
                    >
                      {saving ? 'Đang lưu...' : 'Lưu mẫu quyền Phòng ban'}
                    </button>
                  </div>
                </div>
              )}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
