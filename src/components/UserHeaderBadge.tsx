'use client';

import { usePathname, useRouter } from 'next/navigation';
import { LogOut, UserCircle2 } from 'lucide-react';
import { useAuth } from '@/components/AuthProvider';

export function UserHeaderBadge() {
  const pathname = usePathname();
  const router = useRouter();
  const { userId, profile, loading, signOut } = useAuth();

  if (pathname === '/login') {
    return null;
  }

  // Khi da dang nhap nhung profile dang tai hoac bi null van hien de biet trang thai
  if (!loading && !userId) {
    return null;
  }

  const displayName = profile?.full_name || profile?.email?.split('@')[0] || (loading ? 'Đang tải...' : 'Admin');
  const deptLabel = profile?.department_code || (loading ? '...' : 'chưa gán phòng ban');

  return (
    <header className="w-full h-12 bg-white border-b border-slate-200 px-4 md:px-6 flex items-center justify-end gap-3 sticky top-0 z-30 no-print">
      <button
        onClick={() => router.push('/admin/users')}
        className="flex items-center gap-2 text-right hover:bg-slate-50 rounded-lg px-2 py-1 transition"
        title="Thông tin tài khoản & phân quyền"
      >
        <div className="leading-tight hidden sm:block">
          <div className="text-xs font-semibold text-slate-800">{displayName}</div>
          <div className="text-[10px] text-slate-500">{deptLabel}</div>
        </div>
        <UserCircle2 className="w-6 h-6 text-blue-600 shrink-0" />
      </button>

      <div className="h-5 w-px bg-slate-200" />

      <button
        onClick={signOut}
        className="flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-medium text-red-600 hover:bg-red-50 rounded-lg transition"
        title="Đăng xuất"
      >
        <LogOut className="w-3.5 h-3.5" />
        <span>Đăng xuất</span>
      </button>
    </header>
  );
}
