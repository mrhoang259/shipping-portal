'use client';

import Link from 'next/link';
import { usePathname } from 'next/navigation';
import {
  FileSpreadsheet,
  Package,
  Truck,
  Files,
  BarChart3,
  ClipboardCheck,
  FileText,
  CreditCard,
  LayoutDashboard,
} from 'lucide-react';

const MODULES = [
  { href: '/dashboard', label: 'Dashboard', desc: 'Tổng quan', icon: LayoutDashboard },
  { href: '/', label: '1. Order Summary', desc: 'Import & Shipping Summary', icon: FileSpreadsheet },
  { href: '/packing-list', label: '2. Packing List', desc: 'Tạo PL theo đơn hàng', icon: Package },
  { href: '/load-plan', label: '3. Load Plan', desc: 'Kế hoạch đóng hàng', icon: Truck },
  { href: '/shipping-docs', label: '4. Shipping Docs', desc: 'Invoice & PL nhà máy', icon: Files },
  { href: '/load-plan-reports', label: '5. Load Plan Reports', desc: 'Báo cáo từ Load Plan', icon: BarChart3 },
  { href: '/equipment-inspection', label: '6. Equipment Inspection', desc: 'Kiểm tra phương tiện', icon: ClipboardCheck },
  { href: '/delivery-note', label: '7. Delivery Note', desc: 'Phiếu giao hàng', icon: FileText },
  { href: '/payment-tracking', label: '8. Payment Tracking', desc: 'Theo dõi thanh toán', icon: CreditCard },
];

export default function Sidebar() {
  const pathname = usePathname();

  return (
    <aside className="w-64 shrink-0 bg-slate-900 text-slate-100 flex flex-col min-h-screen border-r border-slate-800 sticky top-0 h-screen">
      <div className="px-5 py-4 border-b border-slate-800">
        <div className="text-base font-bold tracking-tight text-white">WSV Shipping Portal</div>
        <div className="text-[11px] text-slate-400 mt-0.5">8-Module Logistics Workspace</div>
      </div>

      <nav className="flex-1 overflow-y-auto py-3 px-2.5 space-y-1">
        {MODULES.map((m) => {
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
        })}
      </nav>

      <div className="px-4 py-3 border-t border-slate-800 text-[11px] text-slate-400">
        Next.js · Supabase · Vercel
      </div>
    </aside>
  );
}
