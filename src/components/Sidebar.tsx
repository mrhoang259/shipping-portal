'use client';
import OnlineUsers from '@/components/OnlineUsers';

import { useState, useEffect } from 'react';
import Link from 'next/link';
import { usePathname } from 'next/navigation';
import {
  FileSpreadsheet,
  Package,
  Truck,
  Files,
  ClipboardCheck,
  FileText, PackageCheck, QrCode,
  CreditCard,
  ShieldCheck,
  LayoutDashboard,
  Menu,
  X,
  Globe,
} from 'lucide-react';
import { useAuth } from '@/components/AuthProvider';
import LoadPlanDeadlineAlert from '@/components/LoadPlanDeadlineAlert';
import { useLanguage } from '@/components/LanguageProvider';
import type { ModuleKey } from '@/lib/permissions';

interface NavModule {
  href: string;
  labelKey: string;
  descVi: string;
  descEn: string;
  icon: React.ComponentType<{ className?: string }>;
  moduleKey: ModuleKey;
}

const MODULES: NavModule[] = [
  { href: '/dashboard', labelKey: 'nav.dashboard', descVi: 'Tổng quan số liệu', descEn: 'Overview & metrics', icon: LayoutDashboard, moduleKey: 'dashboard' },
  { href: '/', labelKey: 'nav.ordersSummary', descVi: 'Nhập & tổng hợp đơn hàng', descEn: 'Import & shipping summary', icon: FileSpreadsheet, moduleKey: 'orders_summary' },
  { href: '/forecast', labelKey: 'nav.ordersForecast', descVi: 'Dự báo SL & giá tạm tính', descEn: 'Qty forecast & est. price', icon: FileSpreadsheet, moduleKey: 'forecast' },
  { href: '/shipment-tracking', labelKey: 'nav.shipmentTracking', descVi: 'Theo dõi giao hàng', descEn: 'ASP / Other customer', icon: PackageCheck, moduleKey: 'shipment_tracking' },
  { href: '/load-plan', labelKey: 'nav.loadPlan', descVi: 'Kế hoạch đóng hàng', descEn: 'Loading plan & reports', icon: Truck, moduleKey: 'load_plan' },
  { href: '/packing-list', labelKey: 'nav.packingList', descVi: 'Tạo phiếu theo đơn hàng', descEn: 'Manage packing lists', icon: Package, moduleKey: 'packing_list' },
  { href: '/carton-in-out', labelKey: 'Carton Label & Scan', descVi: 'In tem & quét xuất thùng', descEn: 'QR/Barcode labels & scan out', icon: QrCode, moduleKey: 'packing_list' },
  { href: '/shipping-documents', labelKey: 'nav.shippingDocs', descVi: 'Hóa đơn & phiếu đóng gói', descEn: 'Invoices & factory PLs', icon: Files, moduleKey: 'shipping_documents' },
  { href: '/equipment-inspection', labelKey: 'nav.eir', descVi: 'Kiểm tra phương tiện', descEn: 'Container & truck check', icon: ClipboardCheck, moduleKey: 'eir' },
  { href: '/seal-verification', labelKey: 'Seal Verification', descVi: 'Kiểm tra & tồn kho seal', descEn: 'Verify & track seals', icon: ShieldCheck, moduleKey: 'seal_verification' },
  { href: '/delivery-note', labelKey: 'nav.deliveryNote', descVi: 'Phiếu giao hàng', descEn: 'Delivery notes', icon: FileText, moduleKey: 'delivery_note' },
  { href: '/payment-tracking', labelKey: 'nav.paymentTracking', descVi: 'Theo dõi thanh toán', descEn: 'Payment status tracking', icon: CreditCard, moduleKey: 'payment_tracking' },
  { href: '/admin/users', labelKey: 'nav.adminUsers', descVi: 'Phòng ban & phân quyền', descEn: 'Departments & RBAC', icon: ShieldCheck, moduleKey: 'admin_users' },
];

export default function Sidebar() {
  const pathname = usePathname();
  const { loading, isAdmin, hasPermission } = useAuth();
  const { locale, setLocale, t } = useLanguage();
  const [mobileOpen, setMobileOpen] = useState(false);

  useEffect(() => {
    setMobileOpen(false);
  }, [pathname]);

  if (pathname === '/login' || pathname.startsWith('/public/')) {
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
          <div className="text-base font-bold tracking-tight text-white">
            {locale === 'vi' ? 'Cổng Xuất Nhập Khẩu WSV' : 'WSV Shipping Portal'}
          </div>
          <div className="text-[11px] text-slate-400 mt-0.5">
            {locale === 'vi' ? 'Hệ thống quản lý 8 phân hệ' : '8-Module Logistics Workspace'}
          </div>
        </div>
        {isMobile && (
          <button
            onClick={() => setMobileOpen(false)}
            className="p-1.5 rounded-lg text-slate-400 hover:text-white hover:bg-slate-800"
            aria-label={locale === 'vi' ? 'Đóng menu' : 'Close menu'}
          >
            <X className="w-5 h-5" />
          </button>
        )}
      </div>

      <nav className="flex-1 overflow-y-auto py-3 px-2.5 space-y-1">
        {loading ? (
          <div className="px-3 py-2 text-xs text-slate-400">{t('common.loading')}</div>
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
                  <div className="font-medium truncate">{t(m.labelKey)}</div>
                  <div className={`text-[10px] truncate mt-0.5 ${active ? 'text-blue-100' : 'text-slate-400'}`}>
                    {locale === 'vi' ? m.descVi : m.descEn}
                  </div>
                </div>
              </Link>
            );
          })
        )}
      </nav>

      <div className="px-4 py-3 border-t border-slate-800 space-y-2.5">
        <div className="flex items-center justify-between gap-2">
          <span className="flex items-center gap-1.5 text-[11px] text-slate-400">
            <Globe className="w-3.5 h-3.5" />
            {locale === 'vi' ? 'Ngôn ngữ' : 'Language'}
          </span>
          <div className="inline-flex rounded-md bg-slate-800 p-0.5 border border-slate-700">
            <button
              type="button"
              onClick={() => setLocale('vi')}
              className={`px-2 py-0.5 text-[10px] font-semibold rounded transition ${
                locale === 'vi' ? 'bg-blue-600 text-white' : 'text-slate-400 hover:text-white'
              }`}
            >
              VI
            </button>
            <button
              type="button"
              onClick={() => setLocale('en')}
              className={`px-2 py-0.5 text-[10px] font-semibold rounded transition ${
                locale === 'en' ? 'bg-blue-600 text-white' : 'text-slate-400 hover:text-white'
              }`}
            >
              EN
            </button>
          </div>
        </div>
        <OnlineUsers />
      </div>
    </>
  );

  return (
    <>
      <button
        onClick={() => setMobileOpen(true)}
        className="md:hidden fixed top-3 left-3 z-40 p-2 rounded-lg bg-slate-900 text-white shadow-md border border-slate-700 hover:bg-slate-800"
        aria-label={locale === 'vi' ? 'Mở menu' : 'Open menu'}
      >
        <Menu className="w-5 h-5" />
      </button>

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

      <aside className="hidden md:flex w-64 shrink-0 bg-slate-900 text-slate-100 flex-col min-h-screen border-r border-slate-800 sticky top-0 h-screen">
        {renderMenuContent(false)}
      </aside>
      <LoadPlanDeadlineAlert mode="popup" />
    </>
  );
}
