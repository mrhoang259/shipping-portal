'use client';

import { useEffect, useRef, useState } from 'react';
import { usePathname, useRouter } from 'next/navigation';
import {
  ChevronDown,
  Globe,
  KeyRound,
  LogOut,
  Moon,
  ShieldCheck,
  Sun,
  UserCircle2,
  X,
} from 'lucide-react';
import { useAuth } from '@/components/AuthProvider';
import { useLanguage } from '@/components/LanguageProvider';
import { supabase } from '@/lib/supabase';

type ThemeMode = 'dark' | 'light';
const THEME_STORAGE_KEY = 'wsv_theme_mode';

function applyThemeClass(mode: ThemeMode) {
  if (typeof document === 'undefined') return;
  const root = document.documentElement;
  root.classList.remove('theme-dark', 'theme-light');
  root.classList.add(mode === 'dark' ? 'theme-dark' : 'theme-light');
}

export function UserHeaderBadge() {
  const pathname = usePathname();
  const router = useRouter();
  const { userId, profile, loading, signOut } = useAuth();
  const { locale, setLocale } = useLanguage();

  const [themeMode, setThemeMode] = useState<ThemeMode>('light');
  const [menuOpen, setMenuOpen] = useState(false);
  const [showPwdModal, setShowPwdModal] = useState(false);
  const [newPassword, setNewPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [pwdSaving, setPwdSaving] = useState(false);
  const [pwdMsg, setPwdMsg] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  const menuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    try {
      const saved = window.localStorage.getItem(THEME_STORAGE_KEY);
      const initial: ThemeMode = saved === 'dark' ? 'dark' : 'light';
      setThemeMode(initial);
      applyThemeClass(initial);
    } catch {
      applyThemeClass('light');
    }
  }, []);

  const handleSelectTheme = (mode: ThemeMode) => {
    setThemeMode(mode);
    applyThemeClass(mode);
    try {
      window.localStorage.setItem(THEME_STORAGE_KEY, mode);
    } catch {
      // Bỏ qua nếu trình duyệt chặn localStorage
    }
  };

  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        setMenuOpen(false);
      }
    };
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setMenuOpen(false);
        setShowPwdModal(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    document.addEventListener('keydown', handleEsc);
    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
      document.removeEventListener('keydown', handleEsc);
    };
  }, []);

  if (pathname === '/login' || pathname.startsWith('/public/')) {
    return null;
  }

  if (!loading && !userId) {
    return null;
  }

  const isVi = locale === 'vi';
  const displayName =
    profile?.full_name ||
    profile?.email?.split('@')[0] ||
    (loading ? (isVi ? 'Đang tải...' : 'Loading...') : isVi ? 'Người dùng' : 'User');
  const deptLabel =
    profile?.department_code ||
    (loading ? '...' : isVi ? 'Chưa gán phòng ban' : 'Unassigned');
  const emailLabel = profile?.email || '';

  const isAdmin =
    emailLabel.toLowerCase() === 'admin@sungshinvn.com' ||
    String(profile?.department_code || '').trim().toUpperCase() === 'ADMIN' ||
    Boolean((profile?.permissions as Record<string, Record<string, boolean>> | null)?.admin_users?.edit);

  const handleOpenPwdModal = () => {
    setMenuOpen(false);
    setNewPassword('');
    setConfirmPassword('');
    setPwdMsg(null);
    setShowPwdModal(true);
  };

  const handleSubmitPassword = async (e: React.FormEvent) => {
    e.preventDefault();
    setPwdMsg(null);

    if (newPassword.trim().length < 6) {
      setPwdMsg({
        type: 'err',
        text: isVi
          ? 'Mật khẩu mới phải từ 6 ký tự trở lên.'
          : 'New password must be at least 6 characters.',
      });
      return;
    }
    if (newPassword !== confirmPassword) {
      setPwdMsg({
        type: 'err',
        text: isVi ? 'Mật khẩu xác nhận không khớp.' : 'Passwords do not match.',
      });
      return;
    }

    setPwdSaving(true);
    const { error } = await supabase.auth.updateUser({ password: newPassword.trim() });
    setPwdSaving(false);

    if (error) {
      setPwdMsg({
        type: 'err',
        text: isVi ? `Lỗi đổi mật khẩu: ${error.message}` : `Password update failed: ${error.message}`,
      });
      return;
    }

    setPwdMsg({
      type: 'ok',
      text: isVi ? 'Đã đổi mật khẩu thành công!' : 'Password updated successfully!',
    });
    setTimeout(() => {
      setShowPwdModal(false);
    }, 900);
  };

  return (
    <>
      <header className="w-full h-12 bg-white border-b border-slate-200 px-4 md:px-6 flex items-center justify-end sticky top-0 z-30 no-print">
        <div className="relative" ref={menuRef}>
          <button
            type="button"
            onClick={() => setMenuOpen((prev) => !prev)}
            className="flex items-center gap-2 text-right hover:bg-slate-50 rounded-lg px-2 py-1 transition"
            title={isVi ? 'Tài khoản' : 'Account'}
          >
            <div className="leading-tight hidden sm:block">
              <div className="text-xs font-semibold text-slate-800">{displayName}</div>
              <div className="text-[10px] text-slate-500">{deptLabel}</div>
            </div>
            <UserCircle2 className="w-6 h-6 text-blue-600 shrink-0" />
            <ChevronDown className={`w-3.5 h-3.5 text-slate-400 transition ${menuOpen ? 'rotate-180' : ''}`} />
          </button>

          {menuOpen && (
            <div className="absolute right-0 mt-1.5 w-64 rounded-xl border border-slate-200 bg-white shadow-lg py-1.5 z-50 text-xs">
              <div className="px-3 py-2 border-b border-slate-100">
                <div className="font-semibold text-slate-800 truncate">{displayName}</div>
                {emailLabel && (
                  <div className="text-[11px] text-slate-500 truncate">{emailLabel}</div>
                )}
                <div className="mt-1 inline-block px-2 py-0.5 rounded-full bg-blue-50 text-blue-700 text-[10px] font-medium">
                  {isVi ? 'Phòng ban' : 'Department'}: {deptLabel}
                </div>
              </div>

              {isAdmin && (
                <button
                  type="button"
                  onClick={() => {
                    setMenuOpen(false);
                    router.push('/admin/users');
                  }}
                  className="w-full px-3 py-2 flex items-center gap-2 text-slate-700 hover:bg-slate-50 transition"
                >
                  <ShieldCheck className="w-4 h-4 text-blue-600" />
                  <span>{isVi ? 'Quản trị người dùng & Phân quyền' : 'User Management & Permissions'}</span>
                </button>
              )}

              <button
                type="button"
                onClick={handleOpenPwdModal}
                className="w-full px-3 py-2 flex items-center gap-2 text-slate-700 hover:bg-slate-50 transition"
              >
                <KeyRound className="w-4 h-4 text-amber-600" />
                <span>{isVi ? 'Đổi mật khẩu' : 'Change Password'}</span>
              </button>

              <div className="px-3 py-2 border-t border-slate-100 my-1 space-y-2">
                <div>
                  <div className="flex items-center gap-1.5 text-[11px] text-slate-500 mb-1.5">
                    <Globe className="w-3.5 h-3.5" />
                    <span>{isVi ? 'Ngôn ngữ' : 'Language'}</span>
                  </div>
                  <div className="grid grid-cols-2 gap-1.5">
                    <button
                      type="button"
                      onClick={() => setLocale('vi')}
                      className={`px-2 py-1 rounded-md text-[11px] font-medium border transition ${
                        isVi
                          ? 'bg-blue-50 border-blue-300 text-blue-700'
                          : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                      }`}
                    >
                      Tiếng Việt
                    </button>
                    <button
                      type="button"
                      onClick={() => setLocale('en')}
                      className={`px-2 py-1 rounded-md text-[11px] font-medium border transition ${
                        !isVi
                          ? 'bg-blue-50 border-blue-300 text-blue-700'
                          : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                      }`}
                    >
                      English
                    </button>
                  </div>
                </div>

                <div>
                  <div className="flex items-center gap-1.5 text-[11px] text-slate-500 mb-1.5">
                    {themeMode === 'dark' ? (
                      <Moon className="w-3.5 h-3.5 text-slate-600" />
                    ) : (
                      <Sun className="w-3.5 h-3.5 text-amber-500" />
                    )}
                    <span>{isVi ? 'Giao diện (Theme)' : 'Theme'}</span>
                  </div>
                  <div className="grid grid-cols-2 gap-1.5">
                    <button
                      type="button"
                      onClick={() => handleSelectTheme('dark')}
                      className={`px-2 py-1 rounded-md text-[11px] font-medium border transition flex items-center justify-center gap-1 ${
                        themeMode === 'dark'
                          ? 'bg-blue-50 border-blue-300 text-blue-700'
                          : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                      }`}
                    >
                      <Moon className="w-3 h-3" />
                      <span>Dark</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => handleSelectTheme('light')}
                      className={`px-2 py-1 rounded-md text-[11px] font-medium border transition flex items-center justify-center gap-1 ${
                        themeMode === 'light'
                          ? 'bg-blue-50 border-blue-300 text-blue-700'
                          : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                      }`}
                    >
                      <Sun className="w-3 h-3" />
                      <span>Light</span>
                    </button>
                  </div>
                </div>
              </div>

              <button
                type="button"
                onClick={() => {
                  setMenuOpen(false);
                  signOut();
                }}
                className="w-full px-3 py-2 flex items-center gap-2 text-red-600 hover:bg-red-50 transition font-medium"
              >
                <LogOut className="w-4 h-4" />
                <span>{isVi ? 'Đăng xuất' : 'Sign Out'}</span>
              </button>
            </div>
          )}
        </div>
      </header>

      {showPwdModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-sm p-5 space-y-3">
            <div className="flex items-center justify-between border-b border-slate-100 pb-2">
              <h2 className="text-sm font-bold text-slate-800">
                {isVi ? 'Đổi mật khẩu' : 'Change Password'}
              </h2>
              <button
                type="button"
                onClick={() => setShowPwdModal(false)}
                className="text-slate-400 hover:text-slate-700"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {pwdMsg && (
              <div
                className={`px-3 py-2 rounded-lg text-xs border ${
                  pwdMsg.type === 'ok'
                    ? 'bg-sky-50 border-sky-200 text-sky-700'
                    : 'bg-red-50 border-red-200 text-red-700'
                }`}
              >
                {pwdMsg.text}
              </div>
            )}

            <form onSubmit={handleSubmitPassword} className="space-y-3 text-xs">
              <div>
                <label className="block font-medium text-slate-700 mb-1">
                  {isVi ? 'Mật khẩu mới (tối thiểu 6 ký tự)' : 'New password (min. 6 characters)'}
                </label>
                <input
                  type="password"
                  value={newPassword}
                  onChange={(e) => setNewPassword(e.target.value)}
                  className="w-full border border-slate-300 rounded-lg px-3 py-2"
                  placeholder={isVi ? 'Nhập mật khẩu mới' : 'Enter new password'}
                  required
                />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">
                  {isVi ? 'Xác nhận mật khẩu mới' : 'Confirm new password'}
                </label>
                <input
                  type="password"
                  value={confirmPassword}
                  onChange={(e) => setConfirmPassword(e.target.value)}
                  className="w-full border border-slate-300 rounded-lg px-3 py-2"
                  placeholder={isVi ? 'Nhập lại mật khẩu mới' : 'Re-enter new password'}
                  required
                />
              </div>
              <div className="flex items-center justify-end gap-2 pt-1">
                <button
                  type="button"
                  onClick={() => setShowPwdModal(false)}
                  className="px-3 py-1.5 rounded-lg border border-slate-200 text-slate-700 hover:bg-slate-50"
                >
                  {isVi ? 'Hủy' : 'Cancel'}
                </button>
                <button
                  type="submit"
                  disabled={pwdSaving}
                  className="px-3.5 py-1.5 rounded-lg bg-blue-600 text-white font-medium hover:bg-blue-700 disabled:opacity-60"
                >
                  {pwdSaving
                    ? isVi ? 'Đang lưu...' : 'Saving...'
                    : isVi ? 'Lưu mật khẩu' : 'Save Password'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </>
  );
}

