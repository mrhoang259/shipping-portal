'use client';

import React, { createContext, useContext, useEffect, useState, useCallback } from 'react';
import { usePathname, useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabase';
import type {
  Department,
  ModuleKey,
  PermissionAction,
  UserProfile,
} from '@/lib/permissions';

interface AuthContextValue {
  userId: string | null;
  profile: UserProfile | null;
  departments: Department[];
  loading: boolean;
  isAdmin: boolean;
  hasPermission: (module: ModuleKey, action: PermissionAction) => boolean;
  refreshProfile: () => Promise<void>;
  signOut: () => Promise<void>;
}

const AuthContext = createContext<AuthContextValue | null>(null);
const LAST_ACTIVE_KEY = 'wsv_last_active_at';
const IDLE_TIMEOUT_MS = 30 * 60 * 1000; // 30 phut

function clearPopupFlags() {
  try {
    Object.keys(sessionStorage).forEach((k) => {
      if (k.startsWith('wsv_lp_deadline_popup_shown')) {
        sessionStorage.removeItem(k);
      }
    });
  } catch {
    // ignore
  }
}

export function AuthProvider({ children }: { children: React.ReactNode }) {
  const router = useRouter();
  const pathname = usePathname();
  const [userId, setUserId] = useState<string | null>(null);
  const [profile, setProfile] = useState<UserProfile | null>(null);
  const [departments, setDepartments] = useState<Department[]>([]);
  const [loading, setLoading] = useState(true);

  const loadUserData = useCallback(async (uid: string | null) => {
    if (!uid) {
      setProfile(null);
      setLoading(false);
      return;
    }
    const [{ data: prof, error: profErr }, { data: depts, error: deptErr }] = await Promise.all([
      supabase.from('user_profiles').select('*').eq('id', uid).maybeSingle(),
      supabase.from('departments').select('*').order('name'),
    ]);
    
    
    setProfile((prof as UserProfile) || null);
    setDepartments((depts as Department[]) || []);
    setLoading(false);
  }, []);

  useEffect(() => {
    let mounted = true;
    supabase.auth.getSession().then(async ({ data }) => {
      if (!mounted) return;
      const session = data.session;
      if (session?.user?.id) {
        const lastRaw = localStorage.getItem(LAST_ACTIVE_KEY);
        const last = lastRaw ? Number(lastRaw) : 0;
        if (last > 0 && Date.now() - last > IDLE_TIMEOUT_MS) {
          localStorage.removeItem(LAST_ACTIVE_KEY);
          clearPopupFlags();
          await supabase.auth.signOut();
          if (!mounted) return;
          setUserId(null);
          setProfile(null);
          loadUserData(null);
          return;
        }
        localStorage.setItem(LAST_ACTIVE_KEY, String(Date.now()));
      }
      const uid = session?.user?.id ?? null;
      setUserId(uid);
      loadUserData(uid);
    });

    const { data: sub } = supabase.auth.onAuthStateChange((_event, session) => {
      const uid = session?.user?.id ?? null;
      setUserId(uid);
      loadUserData(uid);
    });

    return () => {
      mounted = false;
      sub.subscription.unsubscribe();
    };
  }, [loadUserData]);

  useEffect(() => {
    if (loading) return;
    if (!userId && pathname !== '/login' && !pathname.startsWith('/public/')) {
      router.replace('/login');
    } else if (userId && pathname === '/login') {
      router.replace('/');
    }
  }, [loading, userId, pathname, router]);

  const isAdmin = profile?.department_code === 'admin';

  const hasPermission = useCallback(
    (module: ModuleKey, action: PermissionAction): boolean => {
      if (!profile || !profile.is_active) return false;
      if (profile.department_code === 'admin') return true;
      return Boolean(profile.permissions?.[module]?.[action]);
    },
    [profile]
  );

  const refreshProfile = useCallback(async () => {
    await loadUserData(userId);
  }, [loadUserData, userId]);

  // Cap nhat thoi diem hoat dong cuoi cung khi nguoi dung thao tac hoac truoc khi tat tab
  useEffect(() => {
    if (!userId) return;
    let lastWrite = 0;
    const touch = (force = false) => {
      const now = Date.now();
      if (force || now - lastWrite > 15000) {
        lastWrite = now;
        try {
          localStorage.setItem(LAST_ACTIVE_KEY, String(now));
        } catch {
          // ignore
        }
      }
    };
    const onEvent = () => touch(false);
    const onUnload = () => touch(true);

    touch(true);
    window.addEventListener('pointerdown', onEvent, { passive: true });
    window.addEventListener('keydown', onEvent, { passive: true });
    window.addEventListener('scroll', onEvent, { passive: true });
    window.addEventListener('beforeunload', onUnload);
    window.addEventListener('pagehide', onUnload);

    return () => {
      window.removeEventListener('pointerdown', onEvent);
      window.removeEventListener('keydown', onEvent);
      window.removeEventListener('scroll', onEvent);
      window.removeEventListener('beforeunload', onUnload);
      window.removeEventListener('pagehide', onUnload);
    };
  }, [userId]);

  const signOut = useCallback(async () => {
    try {
      localStorage.removeItem(LAST_ACTIVE_KEY);
    } catch {
      // ignore
    }
    clearPopupFlags();
    await supabase.auth.signOut();
    setUserId(null);
    setProfile(null);
    router.replace('/login');
  }, [router]);

  const shouldBlockRender =
    loading ||
    (!userId && pathname !== '/login' && !pathname.startsWith('/public/')) ||
    (Boolean(userId) && pathname === '/login');

  return (
    <AuthContext.Provider
      value={{
        userId,
        profile,
        departments,
        loading,
        isAdmin,
        hasPermission,
        refreshProfile,
        signOut,
      }}
    >
      {shouldBlockRender ? (
        <div className="min-h-screen flex items-center justify-center bg-slate-50 text-slate-600 text-sm">
          Đang kiểm tra đăng nhập...
        </div>
      ) : (
        children
      )}
    </AuthContext.Provider>
  );
}

export function useAuth() {
  const ctx = useContext(AuthContext);
  if (!ctx) {
    throw new Error('useAuth must be used inside AuthProvider');
  }
  return ctx;
}
