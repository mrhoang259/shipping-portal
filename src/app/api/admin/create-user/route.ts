import { NextRequest, NextResponse } from 'next/server';
import { createClient } from '@supabase/supabase-js';

export async function POST(req: NextRequest) {
  try {
    const supabaseUrl = process.env.NEXT_PUBLIC_SUPABASE_URL;
    const anonKey = process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY;
    const serviceRoleKey = process.env.SUPABASE_SERVICE_ROLE_KEY;

    if (!supabaseUrl || !anonKey || !serviceRoleKey) {
      return NextResponse.json(
        { error: 'Thiếu cấu hình SUPABASE_SERVICE_ROLE_KEY trên server (.env.local).' },
        { status: 500 }
      );
    }

    const authHeader = req.headers.get('authorization') || '';
    const token = authHeader.startsWith('Bearer ') ? authHeader.slice(7).trim() : '';
    if (!token) {
      return NextResponse.json({ error: 'Thiếu phiên đăng nhập (Bearer token).' }, { status: 401 });
    }

    const authClient = createClient(supabaseUrl, anonKey);
    const { data: callerAuth, error: callerErr } = await authClient.auth.getUser(token);
    if (callerErr || !callerAuth.user) {
      return NextResponse.json({ error: 'Phiên đăng nhập không hợp lệ hoặc đã hết hạn.' }, { status: 401 });
    }

    const adminClient = createClient(supabaseUrl, serviceRoleKey, {
      auth: { autoRefreshToken: false, persistSession: false },
    });

    const { data: callerProfile } = await adminClient
      .from('user_profiles')
      .select('department_code, permissions, is_active')
      .eq('id', callerAuth.user.id)
      .maybeSingle();

    const callerEmail = String(callerAuth.user.email || '').toLowerCase();
    const isAdmin =
      callerEmail === 'admin@sungshinvn.com' ||
      String(callerProfile?.department_code || '').trim().toUpperCase() === 'ADMIN' ||
      Boolean((callerProfile?.permissions as Record<string, Record<string, boolean>> | null)?.admin_users?.edit);

    if (!isAdmin) {
      return NextResponse.json({ error: 'Chỉ Admin mới có quyền tạo tài khoản mới.' }, { status: 403 });
    }

    const body = await req.json();
    const email = String(body.email || '').trim().toLowerCase();
    const password = String(body.password || '');
    const fullName = String(body.full_name || '').trim();
    const departmentCode = String(body.department_code || '').trim() || null;

    if (!email || !password) {
      return NextResponse.json({ error: 'Vui lòng nhập đầy đủ Email và Mật khẩu.' }, { status: 400 });
    }
    if (password.length < 6) {
      return NextResponse.json({ error: 'Mật khẩu phải có ít nhất 6 ký tự.' }, { status: 400 });
    }

    const { data: created, error: createErr } = await adminClient.auth.admin.createUser({
      email,
      password,
      email_confirm: true,
      user_metadata: { full_name: fullName || email },
    });

    if (createErr || !created.user) {
      return NextResponse.json(
        { error: createErr?.message || 'Không thể tạo tài khoản Auth.' },
        { status: 400 }
      );
    }

    let defaultPerms: Record<string, Record<string, boolean>> = {};
    if (departmentCode) {
      const { data: deptRow } = await adminClient
        .from('departments')
        .select('default_permissions')
        .eq('code', departmentCode)
        .maybeSingle();
      if (deptRow?.default_permissions) {
        defaultPerms = deptRow.default_permissions as Record<string, Record<string, boolean>>;
      }
    }

    const { error: profileErr } = await adminClient.from('user_profiles').upsert(
      {
        id: created.user.id,
        email,
        full_name: fullName || email.split('@')[0],
        department_code: departmentCode,
        is_active: true,
        permissions: defaultPerms,
        updated_at: new Date().toISOString(),
      },
      { onConflict: 'id' }
    );

    if (profileErr) {
      return NextResponse.json(
        { error: `Đã tạo Auth nhưng lỗi ghi user_profiles: ${profileErr.message}` },
        { status: 500 }
      );
    }

    return NextResponse.json({ ok: true, id: created.user.id, email });
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : 'Lỗi không xác định';
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
