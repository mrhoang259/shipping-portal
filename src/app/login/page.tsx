'use client';

import { FormEvent, useState } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabase';
import { normalizeLoginEmail } from '@/lib/permissions';
import { useLanguage } from '@/components/LanguageProvider';

export default function LoginPage() {
  const router = useRouter();
  const { locale, setLocale } = useLanguage();
  const isVi = locale === 'vi';

  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');
  const [submitting, setSubmitting] = useState(false);

  const handleSubmit = async (e: FormEvent) => {
    e.preventDefault();
    setError('');
    const email = normalizeLoginEmail(username);
    if (!email || !password) {
      setError(
        isVi
          ? 'Vui lòng nhập tên đăng nhập và mật khẩu.'
          : 'Please enter your username and password.'
      );
      return;
    }

    setSubmitting(true);
    const { data, error: signInError } = await supabase.auth.signInWithPassword({
      email,
      password,
    });

    if (signInError || !data.user) {
      setError(
        isVi
          ? 'Sai tên đăng nhập hoặc mật khẩu.'
          : 'Invalid username or password.'
      );
      setSubmitting(false);
      return;
    }

    const { data: prof } = await supabase
      .from('user_profiles')
      .select('is_active')
      .eq('id', data.user.id)
      .maybeSingle();

    if (prof && prof.is_active === false) {
      await supabase.auth.signOut();
      setError(
        isVi
          ? 'Tài khoản này đã bị khóa. Vui lòng liên hệ Quản trị viên.'
          : 'This account has been deactivated. Please contact the Administrator.'
      );
      setSubmitting(false);
      return;
    }

    router.replace('/');
  };

  return (
    <div className="min-h-screen flex items-center justify-center bg-slate-100 p-4">
      <div className="w-full max-w-sm bg-white rounded-xl shadow-md border border-slate-200 p-6 relative">
        <div className="flex justify-end mb-2">
          <div className="inline-flex rounded-md bg-slate-100 p-0.5 border border-slate-200">
            <button
              type="button"
              onClick={() => setLocale('vi')}
              className={`px-2 py-0.5 text-[10px] font-semibold rounded transition ${
                isVi ? 'bg-blue-600 text-white' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              VI
            </button>
            <button
              type="button"
              onClick={() => setLocale('en')}
              className={`px-2 py-0.5 text-[10px] font-semibold rounded transition ${
                !isVi ? 'bg-blue-600 text-white' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              EN
            </button>
          </div>
        </div>

        <div className="mb-6 text-center">
          <h1 className="text-xl font-bold text-slate-800">
            {isVi ? 'Cổng Xuất Nhập Khẩu WSV' : 'WSV Shipping Portal'}
          </h1>
          <p className="text-sm text-slate-500 mt-1">
            {isVi ? 'Đăng nhập hệ thống nội bộ' : 'Internal system sign in'}
          </p>
        </div>

        <form onSubmit={handleSubmit} className="space-y-4">
          <div>
            <label className="block text-sm font-medium text-slate-700 mb-1">
              {isVi ? 'Tên đăng nhập (hoặc thư điện tử)' : 'Username (or Email)'}
            </label>
            <input
              type="text"
              value={username}
              onChange={(e) => setUsername(e.target.value)}
              placeholder={isVi ? 'Ví dụ: admin' : 'e.g. admin'}
              autoComplete="username"
              className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
              required
            />
          </div>

          <div>
            <label className="block text-sm font-medium text-slate-700 mb-1">
              {isVi ? 'Mật khẩu' : 'Password'}
            </label>
            <input
              type="password"
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              placeholder="••••••••"
              autoComplete="current-password"
              className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
              required
            />
          </div>

          {error && (
            <div className="rounded-lg bg-red-50 border border-red-200 text-red-700 text-xs px-3 py-2">
              {error}
            </div>
          )}

          <button
            type="submit"
            disabled={submitting}
            className="w-full rounded-lg bg-blue-600 hover:bg-blue-700 disabled:bg-blue-400 text-white font-medium text-sm py-2.5 transition"
          >
            {submitting
              ? isVi ? 'Đang đăng nhập...' : 'Signing in...'
              : isVi ? 'Đăng nhập' : 'Sign In'}
          </button>
        </form>
      </div>
    </div>
  );
}