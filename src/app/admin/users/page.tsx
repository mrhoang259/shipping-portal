'use client';
import Link from 'next/link';

import { useEffect, useState, useCallback } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabase';
import EirSignoffPresetsManager from '@/components/EirSignoffPresetsManager';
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
  const [tab, setTab] = useState<'users' | 'departments'>('departments');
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
  const [showDeptModal, setShowDeptModal] = useState(false);
  const [deptCodeInput, setDeptCodeInput] = useState('');
  const [deptNameInput, setDeptNameInput] = useState('');
  const [deptDescInput, setDeptDescInput] = useState('');
  const [creatingDept, setCreatingDept] = useState(false);
  const [eirLockDaysInput, setEirLockDaysInput] = useState<string>('15');
  const [savingEirDays, setSavingEirDays] = useState(false);

  const canManage = isAdmin || hasPermission('admin_users', 'view');
  const canConfigEirLockDays = isAdmin || hasPermission('admin_users', 'config_eir_lock_days');

  const fetchData = useCallback(async () => {
    setLoading(true);
    try {
      const [uRes, dRes] = await Promise.all([
        supabase.from('user_profiles').select('*').order('created_at', { ascending: false }),
        supabase.from('departments').select('*').order('name'),
      ]);
      if (uRes.error) {
        setMessage({ type: 'err', text: `Lỗi tải user_profiles: ${uRes.error.message}` });
      }
      if (dRes.error) {
        setMessage({ type: 'err', text: `Lỗi tải departments: ${dRes.error.message}` });
      }
      setUsers((uRes.data as UserProfile[]) || []);
      setDepartments((dRes.data as Department[]) || []);
    } catch (err: any) {
      setMessage({ type: 'err', text: `Lỗi tải dữ liệu phân quyền: ${err?.message || err}` });
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    if (authLoading) return;
    if (canManage) {
      fetchData();
      supabase
        .from('app_settings')
        .select('value')
        .eq('key', 'eir_lock_days')
        .maybeSingle()
        .then(({ data }) => {
          if (data?.value) setEirLockDaysInput(String(data.value));
        });
    } else {
      setLoading(false);
    }
  }, [authLoading, canManage, fetchData]);

  const handleSaveEirLockDays = async () => {
    if (!canConfigEirLockDays) { setMessage({ type: 'err', text: 'Bạn không có quyền cấu hình số ngày khóa EIR.' }); return; }
    const parsed = Number(eirLockDaysInput);
    if (!Number.isFinite(parsed) || parsed < 1 || !Number.isInteger(parsed)) {
      setMessage({ type: 'err', text: 'Số ngày khóa EIR phải là số nguyên dương (tối thiểu 1 ngày).' });
      return;
    }
    setSavingEirDays(true);
    setMessage(null);
    const { error } = await supabase
      .from('app_settings')
      .upsert(
        { key: 'eir_lock_days', value: String(parsed), updated_at: new Date().toISOString() },
        { onConflict: 'key' }
      );
    if (error) {
      setMessage({ type: 'err', text: `Lỗi lưu cấu hình số ngày khóa EIR: ${error.message}` });
    } else {
      setMessage({ type: 'ok', text: `Đã cập nhật số ngày khóa EIR thành ${parsed} ngày.` });
    }
    setSavingEirDays(false);
  };

  const togglePermission = (
    current: PermissionsMap,
    mod: ModuleKey,
    act: PermissionAction
  ): PermissionsMap => {
    const nextMod = { ...(current[mod] || {}) };
    nextMod[act] = !nextMod[act];
    return { ...current, [mod]: nextMod };
  };

  const buildAllNonAdminPermissions = (current: PermissionsMap = {}): PermissionsMap => {
    const next: PermissionsMap = { ...current };
    PERMISSION_MODULES.forEach((m) => {
      if (m.key === 'admin_users') return; // Tuyệt đối không tick Quản lý User & Phân quyền
      const modPerms: Partial<Record<PermissionAction, boolean>> = {};
      m.actions.forEach((act) => {
        modPerms[act] = true;
      });
      next[m.key] = modPerms;
    });
    return next;
  };

  const clearAllPermissions = (): PermissionsMap => ({});

  const handleCreateDepartment = async () => {
    const code = deptCodeInput.trim().toLowerCase().replace(/[^a-z0-9_]/g, '_');
    const name = deptNameInput.trim();
    if (!code || !name) {
      setMessage({ type: 'err', text: 'Vui lòng nhập đầy đủ Mã và Tên phòng ban.' });
      return;
    }
    if (departments.some((d) => d.code.toLowerCase() === code)) {
      setMessage({ type: 'err', text: `Mã phòng ban "${code}" đã tồn tại.` });
      return;
    }
    setCreatingDept(true);
    setMessage(null);
    const { data, error } = await supabase
      .from('departments')
      .insert({
        code,
        name,
        description: deptDescInput.trim(),
        default_permissions: {},
      })
      .select()
      .single();
    setCreatingDept(false);
    if (error) {
      setMessage({ type: 'err', text: `Lỗi tạo phòng ban: ${error.message}` });
      return;
    }
    setShowDeptModal(false);
    setDeptCodeInput('');
    setDeptNameInput('');
    setDeptDescInput('');
    setMessage({ type: 'ok', text: `Đã tạo phòng ban "${name}". Hãy tick cấp quyền bên phải và bấm Lưu.` });
    await fetchData();
    if (data) setSelectedDept(data as Department);
  };

  const handleDeleteDepartment = async (dept: Department) => {
    const usedCount = users.filter((u) => u.department_code === dept.code).length;
    if (usedCount > 0) {
      setMessage({
        type: 'err',
        text: `Không thể xóa "${dept.name}" vì đang có ${usedCount} tài khoản thuộc phòng ban này. Hãy chuyển các tài khoản sang phòng ban khác trước.`,
      });
      return;
    }
    const ok = window.confirm(`Bạn có chắc chắn muốn xóa phòng ban "${dept.name}" (${dept.code})?`);
    if (!ok) return;
    setSaving(true);
    setMessage(null);
    const { error } = await supabase.from('departments').delete().eq('code', dept.code);
    setSaving(false);
    if (error) {
      setMessage({ type: 'err', text: `Lỗi xóa phòng ban: ${error.message}` });
      return;
    }
    if (selectedDept?.code === dept.code) setSelectedDept(null);
    setMessage({ type: 'ok', text: `Đã xóa phòng ban "${dept.name}".` });
    await fetchData();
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

  const handleUpdateUserProfile = async () => {
    if (!selectedUser) return;
    setSaving(true);
    setMessage(null);
    try {
      const res = await fetch('/api/admin/update-user', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          userId: selectedUser.id,
          action: 'update_profile',
          fullName: selectedUser.full_name,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        setMessage({ type: 'err', text: data?.error || 'Lỗi cập nhật tên hiển thị.' });
      } else {
        setMessage({ type: 'ok', text: `Đã cập nhật tên hiển thị cho ${selectedUser.email}` });
        await fetchData();
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Lỗi kết nối server.';
      setMessage({ type: 'err', text: msg });
    } finally {
      setSaving(false);
    }
  };

  const handleResetUserPassword = async () => {
    if (!selectedUser) return;
    const newPassword = window.prompt(`Nhập mật khẩu mới cho ${selectedUser.email} (tối thiểu 6 ký tự):`);
    if (newPassword === null) return;
    if (newPassword.trim().length < 6) {
      setMessage({ type: 'err', text: 'Mật khẩu mới phải từ 6 ký tự trở lên.' });
      return;
    }
    setSaving(true);
    setMessage(null);
    try {
      const res = await fetch('/api/admin/update-user', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          userId: selectedUser.id,
          action: 'reset_password',
          newPassword: newPassword.trim(),
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        setMessage({ type: 'err', text: data?.error || 'Lỗi reset mật khẩu.' });
      } else {
        setMessage({ type: 'ok', text: `Đã đặt lại mật khẩu thành công cho ${selectedUser.email}` });
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Lỗi kết nối server.';
      setMessage({ type: 'err', text: msg });
    } finally {
      setSaving(false);
    }
  };

  const handleToggleUserActive = async () => {
    if (!selectedUser) return;
    const nextActive = !selectedUser.is_active;
    const confirmText = nextActive
      ? `Mở khóa tài khoản ${selectedUser.email}?`
      : `Vô hiệu hóa (Disable) tài khoản ${selectedUser.email}? User sẽ không thể đăng nhập.`;
    if (!window.confirm(confirmText)) return;

    setSaving(true);
    setMessage(null);
    try {
      const res = await fetch('/api/admin/update-user', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          userId: selectedUser.id,
          action: 'toggle_active',
          isActive: nextActive,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        setMessage({ type: 'err', text: data?.error || 'Lỗi thay đổi trạng thái user.' });
      } else {
        setSelectedUser({ ...selectedUser, is_active: nextActive });
        setMessage({
          type: 'ok',
          text: nextActive
            ? `Đã mở khóa tài khoản ${selectedUser.email}`
            : `Đã vô hiệu hóa tài khoản ${selectedUser.email}`,
        });
        await fetchData();
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Lỗi kết nối server.';
      setMessage({ type: 'err', text: msg });
    } finally {
      setSaving(false);
    }
  };
  const handleChangeOwnPassword = async () => {
    const newPassword = window.prompt('Nhập mật khẩu mới của bạn (tối thiểu 6 ký tự):');
    if (newPassword === null) return;
    if (newPassword.trim().length < 6) {
      setMessage({ type: 'err', text: 'Mật khẩu mới phải từ 6 ký tự trở lên.' });
      return;
    }
    setSaving(true);
    setMessage(null);
    const { error } = await supabase.auth.updateUser({ password: newPassword.trim() });
    setSaving(false);
    if (error) {
      setMessage({ type: 'err', text: `Lỗi đổi mật khẩu: ${error.message}` });
    } else {
      setMessage({ type: 'ok', text: 'Đã đổi mật khẩu thành công!' });
    }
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

  const setModuleAll = (
    current: PermissionsMap,
    mod: ModuleKey,
    actions: PermissionAction[],
    value: boolean
  ): PermissionsMap => {
    const nextMod: Partial<Record<PermissionAction, boolean>> = { ...(current[mod] || {}) };
    for (const a of actions) {
      nextMod[a] = value;
    }
    return { ...current, [mod]: nextMod };
  };


  const renderMatrix = (
    perms: PermissionsMap,
    onToggle: (mod: ModuleKey, act: PermissionAction) => void,
    onSetAll?: (mod: ModuleKey, actions: PermissionAction[], value: boolean) => void
  ) => (
    <div className="space-y-3">
      {PERMISSION_MODULES.map((m) => {
        const items = m.actionItems || m.actions.map((a) => ({ key: a, label: ACTION_LABELS[a] || a }));
        const checkedCount = items.filter((it) => Boolean(perms?.[m.key]?.[it.key])).length;
        const allChecked = checkedCount === items.length && items.length > 0;

        return (
          <div
            key={m.key}
            className="border border-slate-200 rounded-xl bg-white overflow-hidden"
          >
            <div className="px-3.5 py-2.5 bg-slate-50 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                <span className="text-xs font-bold text-slate-800">{m.label}</span>
                <span
                  className={`px-2 py-0.5 rounded-full text-[10px] font-semibold ${
                    checkedCount > 0
                      ? 'bg-blue-50 text-blue-700 border border-blue-200'
                      : 'bg-slate-100 text-slate-500 border border-slate-200'
                  }`}
                >
                  {checkedCount}/{items.length} quyền
                </span>
              </div>
              {onSetAll && (
                <div className="flex items-center gap-2 text-[11px]">
                  <button
                    type="button"
                    onClick={() => onSetAll(m.key, items.map((it) => it.key), true)}
                    disabled={allChecked}
                    className="text-blue-600 hover:underline disabled:opacity-40 cursor-pointer"
                  >
                    Chọn hết
                  </button>
                  <span className="text-slate-300">|</span>
                  <button
                    type="button"
                    onClick={() => onSetAll(m.key, items.map((it) => it.key), false)}
                    disabled={checkedCount === 0}
                    className="text-slate-600 hover:underline disabled:opacity-40 cursor-pointer"
                  >
                    Bỏ chọn
                  </button>
                </div>
              )}
            </div>
            <div className="p-3 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">
              {items.map((it) => {
                const checked = Boolean(perms?.[m.key]?.[it.key]);
                return (
                  <label
                    key={it.key}
                    className={`flex items-start gap-2 px-2.5 py-2 rounded-lg border text-xs cursor-pointer transition ${
                      checked
                        ? 'bg-blue-50/60 border-blue-200 text-slate-900'
                        : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                    }`}
                  >
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => onToggle(m.key, it.key)}
                      className="mt-0.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                    />
                    <span className="leading-snug">{it.label}</span>
                  </label>
                );
              })}
            </div>
          </div>
        );
      })}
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
            <Link href="/admin/system-usage" className="px-3 py-1.5 rounded-lg border border-blue-200 bg-blue-50 text-blue-700 text-xs font-medium hover:bg-blue-100">Hạ tầng &amp; Quota</Link><Link href="/admin/audit-logs" className="px-3 py-1.5 text-xs font-semibold rounded-lg border border-blue-200 bg-blue-50 text-blue-700 hover:bg-blue-100 transition">Nhật ký hệ thống</Link>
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
          
</div>
        )}

        <div className="flex gap-2">
          <button
            onClick={() => setTab('departments')}
            className={`px-4 py-2 text-xs font-medium rounded-lg ${tab === 'departments' ? 'bg-blue-600 text-white' : 'bg-white border border-slate-200 text-slate-700'}`}
          >
            Quản lý phòng ban ({departments.length})
          </button>
          <button
            onClick={() => setTab('users')}
            className={`px-4 py-2 text-xs font-medium rounded-lg ${tab === 'users' ? 'bg-blue-600 text-white' : 'bg-white border border-slate-200 text-slate-700'}`}
          >
            Quản lý User ({users.length})
          </button>
          <button type="button" onClick={() => { setMessage(null); setDeptCodeInput(''); setDeptNameInput(''); setDeptDescInput(''); setShowDeptModal(true); }} className="ml-auto px-4 py-2 text-xs font-semibold rounded-lg bg-slate-800 text-white hover:bg-slate-900">+ Tạo phòng ban</button>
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
                <button data-keep-size="true"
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

                  <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2">
                    <div className="flex items-center gap-2 text-xs">
                      <span className="text-slate-600 font-medium">Trạng thái:</span>
                      <span
                        className={`px-2 py-0.5 rounded-full text-[11px] font-semibold ${
                          selectedUser.is_active
                            ? 'bg-emerald-100 text-emerald-700'
                            : 'bg-red-100 text-red-700'
                        }`}
                      >
                        {selectedUser.is_active ? 'Đang hoạt động' : 'Đã vô hiệu hóa'}
                      </span>
                    </div>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={handleResetUserPassword}
                        disabled={saving}
                        className="px-3 py-1.5 text-[11px] font-medium rounded-lg border border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100 disabled:opacity-60"
                      >
                        Reset mật khẩu
                      </button>
                      <button
                        type="button"
                        onClick={handleToggleUserActive}
                        disabled={saving}
                        className={`px-3 py-1.5 text-[11px] font-medium rounded-lg border disabled:opacity-60 ${
                          selectedUser.is_active
                            ? 'border-red-300 bg-red-50 text-red-700 hover:bg-red-100'
                            : 'border-emerald-300 bg-emerald-50 text-emerald-700 hover:bg-emerald-100'
                        }`}
                      >
                        {selectedUser.is_active ? 'Vô hiệu hóa (Disable)' : 'Mở khóa (Enable)'}
                      </button>
                    </div>
                  </div>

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
                <button data-keep-size="true"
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
                  <div className="space-y-3 border-b border-slate-100 pb-3">
                    <div>
                      <h3 className="text-sm font-bold text-slate-800">
                        Phòng ban: {selectedDept.name}{' '}
                        <span className="text-[11px] font-normal text-slate-400">({selectedDept.code})</span>
                      </h3>
                      <p className="text-[11px] text-slate-500">
                        Chỉnh tên, mô tả và bộ quyền mặc định. Khi gán phòng ban này cho User mới, các ô dưới đây sẽ tự động được tick sẵn.
                      </p>
                      <div className="flex flex-wrap gap-2 mt-2">
                        <button
                          type="button"
                          onClick={() =>
                            setSelectedDept({
                              ...selectedDept,
                              default_permissions: buildAllNonAdminPermissions(selectedDept.default_permissions || {}),
                            })
                          }
                          className="px-3 py-1.5 text-[11px] font-semibold rounded-lg bg-blue-50 text-blue-700 border border-blue-200 hover:bg-blue-100"
                        >
                          ✓ Chọn tất cả (trừ Quản lý User &amp; Phân quyền)
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            setSelectedDept({
                              ...selectedDept,
                              default_permissions: clearAllPermissions(),
                            })
                          }
                          className="px-3 py-1.5 text-[11px] font-medium rounded-lg bg-slate-50 text-slate-600 border border-slate-200 hover:bg-slate-100"
                        >
                          Bỏ chọn tất cả
                        </button>
                      </div>
                    </div>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
                      <div>
                        <label className="block font-medium text-slate-700 mb-1">Tên phòng ban</label>
                        <input
                          type="text"
                          value={selectedDept.name || ''}
                          onChange={(e) => setSelectedDept({ ...selectedDept, name: e.target.value })}
                          className="w-full h-7 px-2.5 text-xs rounded-lg border border-slate-300 focus:outline-none focus:ring-2 focus:ring-blue-500"
                        />
                      </div>
                      <div>
                        <label className="block font-medium text-slate-700 mb-1">Mô tả</label>
                        <input
                          type="text"
                          value={selectedDept.description || ''}
                          onChange={(e) => setSelectedDept({ ...selectedDept, description: e.target.value })}
                          placeholder="Nhập mô tả phòng ban..."
                          className="w-full h-7 px-2.5 text-xs rounded-lg border border-slate-300 focus:outline-none focus:ring-2 focus:ring-blue-500"
                        />
                      </div>
                    </div>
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
                      {saving ? 'Đang lưu...' : 'Lưu thay đổi Phòng ban'}
                    </button>
                  </div>
                </div>
              )}
            </div>
          </div>
        )}
      </div>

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
      {/* Modal Tạo phòng ban mới */}
      {showDeptModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl shadow-xl border border-slate-200 w-full max-w-md p-5 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="text-sm font-bold text-slate-800">Tạo phòng ban mới</h3>
              <button
                type="button"
                onClick={() => setShowDeptModal(false)}
                className="text-xs text-slate-500 hover:text-slate-800"
              >
                Đóng
              </button>
            </div>
            <div className="space-y-3">
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Tên phòng ban *</label>
                <input
                  value={deptNameInput}
                  onChange={(e) => {
                    const v = e.target.value;
                    setDeptNameInput(v);
                    if (!deptCodeInput) {
                      setDeptCodeInput(
                        v
                          .normalize('NFD')
                          .replace(/[\u0300-\u036f]/g, '')
                          .toLowerCase()
                          .replace(/[^a-z0-9]+/g, '_')
                          .replace(/^_+|_+$/g, '')
                      );
                    }
                  }}
                  placeholder="Ví dụ: Kế toán, Kho, QC..."
                  className="w-full border border-slate-300 rounded-lg px-3 py-2 text-xs"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Mã phòng ban (code) *</label>
                <input
                  value={deptCodeInput}
                  onChange={(e) => setDeptCodeInput(e.target.value.toLowerCase().replace(/[^a-z0-9_]/g, '_'))}
                  placeholder="Ví dụ: accounting, warehouse, qc"
                  className="w-full border border-slate-300 rounded-lg px-3 py-2 text-xs font-mono"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Mô tả</label>
                <input
                  value={deptDescInput}
                  onChange={(e) => setDeptDescInput(e.target.value)}
                  placeholder="Mô tả ngắn gọn chức năng phòng ban..."
                  className="w-full border border-slate-300 rounded-lg px-3 py-2 text-xs"
                />
              </div>
            </div>
            <div className="flex items-center justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setShowDeptModal(false)}
                className="px-3.5 py-2 text-xs font-medium rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-50"
              >
                Hủy
              </button>
              <button
                type="button"
                onClick={handleCreateDepartment}
                disabled={creatingDept}
                className="px-4 py-2 text-xs font-semibold rounded-lg bg-slate-800 text-white hover:bg-slate-900 disabled:opacity-60"
              >
                {creatingDept ? 'Đang tạo...' : 'Tạo phòng ban'}
              </button>
            </div>
          </div>
        </div>
      )}
              <div className="max-w-6xl mx-auto mt-5 bg-white p-4 rounded-xl border border-slate-200 shadow-sm flex flex-wrap items-center justify-between gap-3">
          <div>
            <div className="text-sm font-semibold text-slate-800">Cấu hình số ngày khóa EIR</div>
            <div className="text-xs text-slate-500">Số ngày tính từ Ex-Factory Date trước khi khóa tạo/sửa (trừ Admin & user có quyền Lock/Unlock).</div>
          </div>
          <div className="flex items-center gap-2">
            <input
              type="number"
              min={1}
              step={1}
              value={eirLockDaysInput}
              disabled={!canConfigEirLockDays}
              onChange={(e) => setEirLockDaysInput(e.target.value)}
              className="w-20 px-2.5 py-1.5 text-sm border border-slate-300 rounded-lg text-center"
            />
            <span className="text-xs text-slate-600">ngày</span>
            <button
              type="button"
              onClick={handleSaveEirLockDays}
              disabled={savingEirDays || !canConfigEirLockDays}
              className="px-3.5 py-1.5 text-xs font-medium rounded-lg bg-blue-600 text-white hover:bg-blue-700 disabled:opacity-50"
            >
              {savingEirDays ? 'Đang lưu...' : 'Lưu'}
            </button>
          </div>
        </div>

        <EirSignoffPresetsManager />
    </div>
  );
}