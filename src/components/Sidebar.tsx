'use client';

import Link from 'next/link';
import { usePathname } from 'next/navigation';
import {
  FileSpreadsheet,
  Package,
  Truck,
  Files,
  ClipboardCheck,
  FileText,
  CreditCard,
  ShieldCheck,
  LayoutDashboard,
} from 'lucide-react';
import { useAuth } from '@/components/AuthProvider';
import type { ModuleKey } from '@/lib/permissions';

interface NavModule {
  href: string;
  label: string;
  desc: string;
  icon: React.ComponentType<{ className?: string }>;
  moduleKey: ModuleKey;
}

const MODULES: NavModule[] = [
  { href: '/dashboard', label: 'Dashboard', desc: 'Tổng quan', icon: LayoutDashboard, moduleKey: 'dashboard' },
  { href: '/', label: 'Orders Summary', desc: 'Import & Shipping Summary', icon: FileSpreadsheet, moduleKey: 'orders_summary' },
  { href: '/load-plan', label: 'Load Plan', desc: 'Kế hoạch đóng hàng', icon: Truck, moduleKey: 'load_plan' },
  { href: '/packing-list', label: 'Packing List', desc: 'Tạo PL theo đơn hàng', icon: Package, moduleKey: 'packing_list' },
  { href: '/shipping-docs', label: 'Shipping Documents', desc: 'Invoice & PL nhà máy', icon: Files, moduleKey: 'shipping_documents' },
  { href: '/equipment-inspection', label: 'Equipment Inspection', desc: 'Kiểm tra phương tiện', icon: ClipboardCheck, moduleKey: 'eir' },
  { href: '/delivery-note', label: 'Delivery Note', desc: 'Phiếu giao hàng', icon: FileText, moduleKey: 'delivery_note' },
  { href: '/payment-tracking', label: 'Payment Tracking', desc: 'Theo dõi thanh toán', icon: CreditCard, moduleKey: 'payment_tracking' },
  { href: '/admin/users', label: 'Quản trị User', desc: 'Phòng ban & phân quyền', icon: ShieldCheck, moduleKey: 'admin_users' },
];

export default function Sidebar() {
  const pathname = usePathname();
  const { loading, isAdmin, hasPermission } = useAuth();

  if (pathname === '/login') {
    return null;
  }

  const visibleModules = MODULES.filter((m) => {
    if (loading) return false;
    if (isAdmin) return true;
    return hasPermission(m.moduleKey, 'view');
  });

  return (
    <aside className="w-64 shrink-0 bg-slate-900 text-slate-100 flex flex-col min-h-screen border-r border-slate-800 sticky top-0 h-screen">
      <div className="px-5 py-4 border-b border-slate-800">
        <div className="text-base font-bold tracking-tight text-white">WSV Shipping Portal</div>
        <div className="text-[11px] text-slate-400 mt-0.5">8-Module Logistics Workspace</div>
      </div>

      <nav className="flex-1 overflow-y-auto py-3 px-2.5 space-y-1">
        {loading ? (
          <div className="px-3 py-2 text-xs text-slate-400">Đang tải menu...</div>
        ) : (
          visibleModules.map((m) => {
            const Icon = m.icon;
            const active = pathname === m.href;
            return (
              <Link
                key={m.href}
                href={m.href}
                className={`flex items-start gap-2.5 px-3 py-2.5 rounded-lg text-sm transition ${
                  active
                    ? 'bg-blue-600 text-white shadow-sm'
                    : 'text-slate-300 hover:bg-slate-800 hover:text-white'
                }`}
              >
                <Icon className="w-4 h-4 mt-0.5 shrink-0" />
                <div className="min-w-0 leading-tight">
                  <div className="font-medium truncate">{m.label}</div>
                  <div className={`text-[10px] truncate mt-0.5 ${active ? 'text-blue-100' : 'text-slate-400'}`}>
                    {m.desc}
                  </div>
                </div>
              </Link>
            );
          })
        )}
      </nav>

      <div className="px-4 py-3 border-t border-slate-800 text-[11px] text-slate-400">
        Next.js · Supabase · Vercel
      </div>
    </aside>
  );
}
