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
    supabase.auth.getSession().then(({ data }) => {
      if (!mounted) return;
      const uid = data.session?.user?.id ?? null;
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

  const signOut = useCallback(async () => {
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
