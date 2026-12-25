'use client';

import { useEffect, useRef } from 'react';
import { supabase } from '@/lib/supabase';

export default function AuthAuditListener() {
  const lastEventRef = useRef<string>('');

  useEffect(() => {
    const { data: sub } = supabase.auth.onAuthStateChange(async (event, session) => {
      if (event !== 'SIGNED_IN' && event !== 'SIGNED_OUT') return;

      const email = session?.user?.email ?? 'unknown';
      const dedupeKey = `${event}:${email}:${Math.floor(Date.now() / 5000)}`;
      if (lastEventRef.current === dedupeKey) return;
      lastEventRef.current = dedupeKey;

      try {
        await supabase.from('load_plan_audit_logs').insert({
          module: 'auth',
          user_email: email,
          action: event === 'SIGNED_IN' ? 'login' : 'logout',
          target_ref: email,
          details: { event, userAgent: typeof navigator !== 'undefined' ? navigator.userAgent : '' },
        });
      } catch (err) {
        console.warn('Auth audit log skipped:', err);
      }
    });

    return () => {
      sub.subscription.unsubscribe();
    };
  }, []);

  return null;
}