'use client';

import { useEffect, useState } from 'react';
import { supabase } from '@/lib/supabase';

interface PresenceUser {
  id: string;
  name: string;
  email: string;
  avatar_url?: string;
}

function getInitials(name: string) {
  const parts = name.trim().split(/\s+/);
  if (parts.length >= 2) {
    return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
  }
  return name.slice(0, 2).toUpperCase();
}

export default function OnlineUsers() {
  const [users, setUsers] = useState<PresenceUser[]>([]);
  const [isAdmin, setIsAdmin] = useState(false);

  useEffect(() => {
    let channel: ReturnType<typeof supabase.channel> | null = null;
    let isMounted = true;

    const initPresence = async () => {
      const { data: authData } = await supabase.auth.getUser();
      const authUser = authData?.user;
      if (!authUser || !isMounted) return;

      const { data: profile } = await supabase
        .from('user_profiles')
        .select('*')
        .eq('id', authUser.id)
        .maybeSingle();

      const roleVal = String(profile?.role || profile?.department_code || '').toLowerCase();
      const emailVal = String(profile?.email || authUser.email || '').toLowerCase();
      const adminFlag =
        roleVal === 'admin' ||
        profile?.is_admin === true ||
        emailVal.startsWith('admin@');

      if (isMounted) setIsAdmin(adminFlag);

      const me: PresenceUser = {
        id: authUser.id,
        name:
          profile?.full_name ||
          authUser.user_metadata?.full_name ||
          authUser.email?.split('@')[0] ||
          'User',
        email: profile?.email || authUser.email || '',
        avatar_url: profile?.avatar_url || authUser.user_metadata?.avatar_url || '',
      };

      if (!isMounted) return;

      // Xoa channel trung ten neu con ton tai truoc khi tao moi
      supabase
        .getChannels()
        .filter((ch) => ch.topic === 'realtime:wsv-online-users')
        .forEach((ch) => {
          supabase.removeChannel(ch);
        });

      channel = supabase.channel('wsv-online-users', {
        config: {
          presence: { key: me.id },
        },
      });

      channel
        .on('presence', { event: 'sync' }, () => {
          if (!channel || !isMounted) return;
          const state = channel.presenceState<PresenceUser>();
          const uniqueMap = new Map<string, PresenceUser>();
          Object.values(state).forEach((entries) => {
            if (entries && entries.length > 0) {
              const u = entries[0];
              if (u?.id) uniqueMap.set(u.id, u);
            }
          });
          setUsers(Array.from(uniqueMap.values()));
        })
        .subscribe(async (status) => {
          if (status === 'SUBSCRIBED' && channel) {
            await channel.track(me);
          }
        });
    };

    initPresence();

    return () => {
      isMounted = false;
      if (channel) {
        supabase.removeChannel(channel);
      }
    };
  }, []);

  if (users.length === 0) return null;

  return (
    <div className="flex items-center justify-between px-2 py-1 rounded-full bg-slate-800/80 border border-slate-700/70">
      {isAdmin ? (
        <div className="flex items-center -space-x-1">
          {users.slice(0, 8).map((u) => (
            <div key={u.id} className="relative group" title={u.name}>
              {u.avatar_url ? (
                <img
                  src={u.avatar_url}
                  alt={u.name}
                  className="w-4 h-4 rounded-full object-cover ring-1 ring-slate-900 bg-slate-700"
                />
              ) : (
                <div className="w-4 h-4 rounded-full bg-blue-600 text-white text-[8px] font-medium flex items-center justify-center ring-1 ring-slate-900 select-none">
                  {getInitials(u.name)}
                </div>
              )}
              <span className="absolute -bottom-0.5 -right-0.5 w-1.5 h-1.5 rounded-full bg-sky-400 ring-1 ring-slate-900" />
              <div className="pointer-events-none opacity-0 group-hover:opacity-100 transition-opacity absolute bottom-full left-1/2 -translate-x-1/2 mb-1 px-1.5 py-0.5 rounded bg-slate-950 text-white text-[9px] whitespace-nowrap border border-slate-700 shadow-lg z-50">
                {u.name}
              </div>
            </div>
          ))}
          {users.length > 8 && (
            <div className="w-4 h-4 rounded-full bg-slate-700 text-slate-200 text-[8px] flex items-center justify-center ring-1 ring-slate-900">
              +{users.length - 8}
            </div>
          )}
        </div>
      ) : (
        <div className="flex items-center gap-1.5">
          <span className="w-1.5 h-1.5 rounded-full bg-sky-400" />
          <span className="text-[10px] text-slate-300">Online</span>
        </div>
      )}

      <span className="inline-flex items-center justify-center min-w-[18px] h-[18px] px-1 rounded-full bg-sky-500/20 text-sky-300 text-[10px] font-medium">
        {users.length}
      </span>
    </div>
  );
}