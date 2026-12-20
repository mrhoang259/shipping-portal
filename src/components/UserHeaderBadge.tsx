'use client';

import { useEffect, useRef, useState } from 'react';
import { usePathname, useRouter } from 'next/navigation';
import {
  ChevronDown,
  Globe,
  KeyRound,
  LogOut,
  ShieldCheck,
  UserCircle2,
  X,
} from 'lucide-react';
import { useAuth } from '@/components/AuthProvider';
import { supabase } from '@/lib/supabase';

export function UserHeaderBadge() {
  const pathname = usePathname();
  const router = useRouter();
  const { userId, profile, loading, signOut } = useAuth();

  const [menuOpen, setMenuOpen] = useState(false);
  const [lang, setLang] = useState<'vi' | 'en'>('vi');
  const [showPwdModal, setShowPwdModal] = useState(false);
  const [newPassword, setNewPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [pwdSaving, setPwdSaving] = useState(false);
  const [pwdMsg, setPwdMsg] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  const menuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    try {
      const saved = localStorage.getItem('wsv_lang');
      if (saved === 'en' || saved === 'vi') {
        setLang(saved);
      }
    } catch {
      // ignore storage errors
    }
  }, []);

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

  if (pathname === '/login') {
    return null;
  }

  if (!loading && !userId) {
    return null;
  }

  const displayName =
    profile?.full_name ||
    profile?.email?.split('@')[0] ||
    (loading ? 'Đang tải...' : 'User');
  const deptLabel = profile?.department_code || (loading ? '...' : 'chưa gán phòng ban');
  const emailLabel = profile?.email || '';

  const isAdmin =
    emailLabel.toLowerCase() === 'admin@sungshinvn.com' ||
    String(profile?.department_code || '').trim().toUpperCase() === 'ADMIN' ||
    Boolean((profile?.permissions as Record<string, Record<string, boolean>> | null)?.admin_users?.edit);

  const handleSelectLang = (next: 'vi' | 'en') => {
    setLang(next);
    try {
      localStorage.setItem('wsv_lang', next);
    } catch {
      // ignore
    }
  };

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
      setPwdMsg({ type: 'err', text: 'Mật khẩu mới phải từ 6 ký tự trở lên.' });
      return;
    }
    if (newPassword !== confirmPassword) {
      setPwdMsg({ type: 'err', text: 'Mật khẩu xác nhận không khớp.' });
      return;
    }

    setPwdSaving(true);
    const { error } = await supabase.auth.updateUser({ password: newPassword.trim() });
    setPwdSaving(false);

    if (error) {
      setPwdMsg({ type: 'err', text: `Lỗi đổi mật khẩu: ${error.message}` });
      return;
    }

    setPwdMsg({ type: 'ok', text: 'Đã đổi mật khẩu thành công!' });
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
            title="Tài khoản"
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
              {/* Profile summary */}
              <div className="px-3 py-2 border-b border-slate-100">
                <div className="font-semibold text-slate-800 truncate">{displayName}</div>
                {emailLabel && (
                  <div className="text-[11px] text-slate-500 truncate">{emailLabel}</div>
                )}
                <div className="mt-1 inline-block px-2 py-0.5 rounded-full bg-blue-50 text-blue-700 text-[10px] font-medium">
                  Phòng ban: {deptLabel}
                </div>
              </div>

              {/* Admin link (only for admin) */}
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
                  <span>Quản trị User & Phân quyền</span>
                </button>
              )}

              {/* Change password */}
              <button
                type="button"
                onClick={handleOpenPwdModal}
                className="w-full px-3 py-2 flex items-center gap-2 text-slate-700 hover:bg-slate-50 transition"
              >
                <KeyRound className="w-4 h-4 text-amber-600" />
                <span>Đổi mật khẩu</span>
              </button>

              {/* Language switcher */}
              <div className="px-3 py-2 border-t border-b border-slate-100 my-1">
                <div className="flex items-center gap-1.5 text-[11px] text-slate-500 mb-1.5">
                  <Globe className="w-3.5 h-3.5" />
                  <span>Ngôn ngữ</span>
                </div>
                <div className="grid grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    onClick={() => handleSelectLang('vi')}
                    className={`px-2 py-1 rounded-md text-[11px] font-medium border transition ${
                      lang === 'vi'
                        ? 'bg-blue-50 border-blue-300 text-blue-700'
                        : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                    }`}
                  >
                    Tiếng Việt
                  </button>
                  <button
                    type="button"
                    onClick={() => handleSelectLang('en')}
                    className={`px-2 py-1 rounded-md text-[11px] font-medium border transition ${
                      lang === 'en'
                        ? 'bg-blue-50 border-blue-300 text-blue-700'
                        : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                    }`}
                  >
                    English
                  </button>
                </div>
              </div>

              {/* Logout */}
              <button
                type="button"
                onClick={() => {
                  setMenuOpen(false);
                  signOut();
                }}
                className="w-full px-3 py-2 flex items-center gap-2 text-red-600 hover:bg-red-50 transition font-medium"
              >
                <LogOut className="w-4 h-4" />
                <span>Đăng xuất</span>
              </button>
            </div>
          )}
        </div>
      </header>

      {/* Change password modal */}
      {showPwdModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-sm p-5 space-y-3">
            <div className="flex items-center justify-between border-b border-slate-100 pb-2">
              <h2 className="text-sm font-bold text-slate-800">Đổi mật khẩu</h2>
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
                    ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
                    : 'bg-red-50 border-red-200 text-red-700'
                }`}
              >
                {pwdMsg.text}
              </div>
            )}

            <form onSubmit={handleSubmitPassword} className="space-y-3 text-xs">
              <div>
                <label className="block font-medium text-slate-700 mb-1">
                  Mật khẩu mới (tối thiểu 6 ký tự)
                </label>
                <input
                  type="password"
                  value={newPassword}
                  onChange={(e) => setNewPassword(e.target.value)}
                  className="w-full border border-slate-300 rounded-lg px-3 py-2"
                  placeholder="Nhập mật khẩu mới"
                  required
                />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">
                  Xác nhận mật khẩu mới
                </label>
                <input
                  type="password"
                  value={confirmPassword}
                  onChange={(e) => setConfirmPassword(e.target.value)}
                  className="w-full border border-slate-300 rounded-lg px-3 py-2"
                  placeholder="Nhập lại mật khẩu mới"
                  required
                />
              </div>
              <div className="flex items-center justify-end gap-2 pt-1">
                <button
                  type="button"
                  onClick={() => setShowPwdModal(false)}
                  className="px-3 py-1.5 rounded-lg border border-slate-200 text-slate-700 hover:bg-slate-50"
                >
                  Hủy
                </button>
                <button
                  type="submit"
                  disabled={pwdSaving}
                  className="px-3.5 py-1.5 rounded-lg bg-blue-600 text-white font-medium hover:bg-blue-700 disabled:opacity-60"
                >
                  {pwdSaving ? 'Đang lưu...' : 'Lưu mật khẩu'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </>
  );
}
