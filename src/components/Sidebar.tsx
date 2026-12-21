'use client';

import { useState, useEffect } from 'react';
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
  Menu,
  X,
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
  const [mobileOpen, setMobileOpen] = useState(false);

  // Tự động đóng menu khi chuyển trang trên điện thoại
  useEffect(() => {
    setMobileOpen(false);
  }, [pathname]);

  if (pathname === '/login') {
    return null;
  }

  const visibleModules = MODULES.filter((m) => {
    if (loading) return false;
    if (isAdmin) return true;
    return hasPermission(m.moduleKey, 'view');
  });

  const renderMenuContent = (isMobile: boolean) => (
    <>
      <div className="px-5 py-4 border-b border-slate-800 flex items-center justify-between">
        <div>
          <div className="text-base font-bold tracking-tight text-white">WSV Shipping Portal</div>
          <div className="text-[11px] text-slate-400 mt-0.5">8-Module Logistics Workspace</div>
        </div>
        {isMobile && (
          <button
            onClick={() => setMobileOpen(false)}
            className="p-1.5 rounded-lg text-slate-400 hover:text-white hover:bg-slate-800"
            aria-label="Đóng menu"
          >
            <X className="w-5 h-5" />
          </button>
        )}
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
                onClick={() => isMobile && setMobileOpen(false)}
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
    </>
  );

  return (
    <>
      {/* Nút mở menu trên điện thoại (< 768px) */}
      <button
        onClick={() => setMobileOpen(true)}
        className="md:hidden fixed top-3 left-3 z-40 p-2 rounded-lg bg-slate-900 text-white shadow-md border border-slate-700 hover:bg-slate-800"
        aria-label="Mở menu"
      >
        <Menu className="w-5 h-5" />
      </button>

      {/* Drawer trên điện thoại (< 768px) */}
      {mobileOpen && (
        <div className="md:hidden fixed inset-0 z-50 flex">
          <div
            className="fixed inset-0 bg-black/50 backdrop-blur-[1px]"
            onClick={() => setMobileOpen(false)}
          />
          <aside className="relative z-10 w-64 max-w-[80vw] bg-slate-900 text-slate-100 flex flex-col h-full shadow-2xl border-r border-slate-800">
            {renderMenuContent(true)}
          </aside>
        </div>
      )}

      {/* Sidebar cố định trên máy tính (>= 768px) */}
      <aside className="hidden md:flex w-64 shrink-0 bg-slate-900 text-slate-100 flex-col min-h-screen border-r border-slate-800 sticky top-0 h-screen">
        {renderMenuContent(false)}
      </aside>
    </>
  );
}