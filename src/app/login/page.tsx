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
    <div className="min-h-screen flex flex-col lg:flex-row bg-white">
      {/* Left panel: Hero image */}
      <div className="relative hidden lg:flex lg:w-2/3 min-h-screen overflow-hidden bg-slate-900">
        <img
          src="/images/login-bg.jpg"
          alt="WSV Automated Manufacturing"
          className="absolute inset-0 w-full h-full object-cover object-center"
        />
        <div className="absolute inset-0 bg-gradient-to-t from-slate-950/85 via-slate-900/20 to-slate-900/10" />
        <div className="relative z-10 mt-auto p-10 xl:p-12 text-white">
          <h2 className="text-3xl font-bold tracking-tight">
            {isVi ? 'CỔNG XUẤT NHẬP KHẨU WSV' : 'WSV SHIPPING PORTAL'}
          </h2>
          <p className="text-base text-slate-200 mt-2">
            {isVi
              ? 'Quản lý Vận hành & Logistics Xuất khẩu'
              : 'Export Logistics & Operations Management'}
          </p>
          <p className="text-xs text-slate-300/80 mt-1">
            {isVi
              ? 'Hệ thống quản lý chứng từ & lô hàng nội bộ'
              : 'Automated Production & Shipment Operations'}
          </p>
        </div>
      </div>

      {/* Right panel: Login form */}
      <div className="relative w-full lg:w-1/3 flex flex-col justify-center items-center p-6 sm:p-10 lg:p-12 bg-white">
        <div className="absolute top-5 right-5 sm:top-6 sm:right-6">
          <div className="inline-flex rounded-md bg-slate-100 p-0.5 border border-slate-200">
            <button
              type="button"
              data-keep-size="true"
              onClick={() => setLocale('vi')}
              className={`px-2.5 py-1 text-[11px] font-semibold rounded transition cursor-pointer ${
                isVi ? 'bg-blue-600 text-white shadow-sm' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              VI
            </button>
            <button
              type="button"
              data-keep-size="true"
              onClick={() => setLocale('en')}
              className={`px-2.5 py-1 text-[11px] font-semibold rounded transition cursor-pointer ${
                !isVi ? 'bg-blue-600 text-white shadow-sm' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              EN
            </button>
          </div>
        </div>

        <div className="w-full max-w-sm">
          <div className="flex justify-center mb-5">
            <span className="inline-flex items-center gap-2 px-3 py-1 rounded-full border border-slate-200 bg-slate-50 text-xs text-slate-700">
              <span className="font-bold text-slate-900">WSV</span>
              <span className="text-slate-300">|</span>
              <span>Shipping Portal</span>
            </span>
          </div>

          <div className="mb-7 text-center">
            <h1 className="text-2xl font-bold text-slate-900">
              {isVi ? 'Đăng nhập' : 'Sign In'}
            </h1>
            <p className="text-sm text-slate-500 mt-1.5">
              {isVi
                ? 'Truy cập hệ thống quản lý vận hành & xuất khẩu'
                : 'Access your shipping & logistics dashboard'}
            </p>
          </div>

          <form onSubmit={handleSubmit} className="space-y-4">
            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1.5">
                {isVi ? 'Tên đăng nhập (hoặc Email)' : 'Username (or Email)'}
              </label>
              <input
                type="text"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                placeholder={isVi ? 'Ví dụ: admin' : 'e.g. admin'}
                autoComplete="username"
                className="w-full h-10 rounded-lg border border-slate-300 px-3.5 text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition"
                required
              />
            </div>

            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1.5">
                {isVi ? 'Mật khẩu' : 'Password'}
              </label>
              <input
                type="password"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="••••••••"
                autoComplete="current-password"
                className="w-full h-10 rounded-lg border border-slate-300 px-3.5 text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition"
                required
              />
            </div>

            {error && (
              <div className="rounded-lg bg-red-50 border border-red-200 text-red-700 text-xs px-3 py-2.5">
                {error}
              </div>
            )}

            <button
              type="submit"
              data-keep-size="true"
              disabled={submitting}
              className="w-full h-10 rounded-lg bg-blue-600 hover:bg-blue-700 disabled:bg-blue-400 text-white font-semibold text-sm transition cursor-pointer shadow-sm"
            >
              {submitting
                ? isVi ? 'Đang đăng nhập...' : 'Signing in...'
                : isVi ? 'Đăng nhập' : 'Sign In'}
            </button>
          </form>

          <p className="text-center text-xs text-slate-400 mt-8">
            © 2026 WSV Shipping Portal. All rights reserved.
          </p>
        </div>
      </div>
    </div>
  );
}