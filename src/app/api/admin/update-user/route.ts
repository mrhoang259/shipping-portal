import { NextRequest, NextResponse } from 'next/server';
import { createClient } from '@supabase/supabase-js';

export async function POST(req: NextRequest) {
  try {
    const supabaseUrl = process.env.NEXT_PUBLIC_SUPABASE_URL;
    const serviceRoleKey = process.env.SUPABASE_SERVICE_ROLE_KEY;

    if (!supabaseUrl || !serviceRoleKey) {
      return NextResponse.json(
        { error: 'Thiếu cấu hình NEXT_PUBLIC_SUPABASE_URL hoặc SUPABASE_SERVICE_ROLE_KEY trên server.' },
        { status: 500 }
      );
    }

    const adminClient = createClient(supabaseUrl, serviceRoleKey, {
      auth: { autoRefreshToken: false, persistSession: false },
    });

    const body = await req.json();
    const { userId, action, fullName, newPassword, isActive } = body as {
      userId?: string;
      action?: 'update_profile' | 'reset_password' | 'toggle_active';
      fullName?: string;
      newPassword?: string;
      isActive?: boolean;
    };

    if (!userId || !action) {
      return NextResponse.json({ error: 'Thiếu userId hoặc action.' }, { status: 400 });
    }

    if (action === 'update_profile') {
      const cleanName = (fullName || '').trim();
      if (!cleanName) {
        return NextResponse.json({ error: 'Tên hiển thị không được để trống.' }, { status: 400 });
      }

      const { error: dbErr } = await adminClient
        .from('user_profiles')
        .update({ full_name: cleanName })
        .eq('id', userId);
      if (dbErr) {
        return NextResponse.json({ error: dbErr.message }, { status: 500 });
      }

      await adminClient.auth.admin.updateUserById(userId, {
        user_metadata: { full_name: cleanName },
      });

      return NextResponse.json({ ok: true, full_name: cleanName });
    }

    if (action === 'reset_password') {
      if (!newPassword || newPassword.length < 6) {
        return NextResponse.json({ error: 'Mật khẩu mới phải từ 6 ký tự trở lên.' }, { status: 400 });
      }

      const { error: authErr } = await adminClient.auth.admin.updateUserById(userId, {
        password: newPassword,
      });
      if (authErr) {
        return NextResponse.json({ error: authErr.message }, { status: 500 });
      }

      return NextResponse.json({ ok: true });
    }

    if (action === 'toggle_active') {
      const nextActive = Boolean(isActive);
      const { error: authErr } = await adminClient.auth.admin.updateUserById(userId, {
        ban_duration: nextActive ? 'none' : '876000h',
      });
      if (authErr) {
        return NextResponse.json({ error: authErr.message }, { status: 500 });
      }

      const { error: dbErr } = await adminClient
        .from('user_profiles')
        .update({ is_active: nextActive })
        .eq('id', userId);
      if (dbErr) {
        return NextResponse.json({ error: dbErr.message }, { status: 500 });
      }

      return NextResponse.json({ ok: true, is_active: nextActive });
    }

    return NextResponse.json({ error: 'Action không hợp lệ.' }, { status: 400 });
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'Lỗi server không xác định.';
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
