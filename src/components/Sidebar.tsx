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
  FileText,
  PackageCheck,
  QrCode,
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
  iconColor: string;
  iconBg: string;
  moduleKey: ModuleKey;
}

const MODULES: NavModule[] = [
  { href: '/dashboard', labelKey: 'nav.dashboard', descVi: 'Tổng quan số liệu', descEn: 'Overview & metrics', icon: LayoutDashboard, iconColor: 'text-sky-600', iconBg: 'bg-sky-100/90', moduleKey: 'dashboard' },
  { href: '/', labelKey: 'nav.ordersSummary', descVi: 'Nhập & tổng hợp đơn hàng', descEn: 'Import & shipping summary', icon: FileSpreadsheet, iconColor: 'text-blue-600', iconBg: 'bg-blue-100/90', moduleKey: 'orders_summary' },
  { href: '/forecast', labelKey: 'nav.ordersForecast', descVi: 'Dự báo SL & giá tạm tính', descEn: 'Qty forecast & est. price', icon: FileSpreadsheet, iconColor: 'text-indigo-600', iconBg: 'bg-indigo-100/90', moduleKey: 'forecast' },
  { href: '/shipment-tracking', labelKey: 'nav.shipmentTracking', descVi: 'Theo dõi giao hàng', descEn: 'ASP / Other customer', icon: PackageCheck, iconColor: 'text-sky-600', iconBg: 'bg-sky-100/90', moduleKey: 'shipment_tracking' },
  { href: '/load-plan', labelKey: 'nav.loadPlan', descVi: 'Kế hoạch đóng hàng', descEn: 'Loading plan & reports', icon: Truck, iconColor: 'text-amber-600', iconBg: 'bg-amber-100/90', moduleKey: 'load_plan' },
  { href: '/packing-list', labelKey: 'nav.packingList', descVi: 'Tạo phiếu theo đơn hàng', descEn: 'Manage packing lists', icon: Package, iconColor: 'text-sky-600', iconBg: 'bg-sky-100/90', moduleKey: 'packing_list' },
  { href: '/carton-in-out', labelKey: 'Carton Label & Scan', descVi: 'In tem & quét xuất thùng', descEn: 'QR/Barcode labels & scan out', icon: QrCode, iconColor: 'text-purple-600', iconBg: 'bg-purple-100/90', moduleKey: 'packing_list' },
  { href: '/shipping-documents', labelKey: 'nav.shippingDocs', descVi: 'Hóa đơn & phiếu đóng gói', descEn: 'Invoices & factory PLs', icon: Files, iconColor: 'text-sky-600', iconBg: 'bg-sky-100/90', moduleKey: 'shipping_documents' },
  { href: '/equipment-inspection', labelKey: 'nav.eir', descVi: 'Kiểm tra phương tiện', descEn: 'Container & truck check', icon: ClipboardCheck, iconColor: 'text-rose-600', iconBg: 'bg-rose-100/90', moduleKey: 'eir' },
  { href: '/seal-verification', labelKey: 'Seal Verification', descVi: 'Kiểm tra & tồn kho seal', descEn: 'Verify & track seals', icon: ShieldCheck, iconColor: 'text-sky-600', iconBg: 'bg-sky-100/90', moduleKey: 'seal_verification' },
  { href: '/delivery-note', labelKey: 'nav.deliveryNote', descVi: 'Phiếu giao hàng', descEn: 'Delivery notes', icon: FileText, iconColor: 'text-sky-600', iconBg: 'bg-sky-100/90', moduleKey: 'delivery_note' },
  { href: '/payment-tracking', labelKey: 'nav.paymentTracking', descVi: 'Theo dõi thanh toán', descEn: 'Payment status tracking', icon: CreditCard, iconColor: 'text-amber-600', iconBg: 'bg-amber-100/90', moduleKey: 'payment_tracking' },
  { href: '/admin/users', labelKey: 'nav.adminUsers', descVi: 'Phòng ban & phân quyền', descEn: 'Departments & RBAC', icon: ShieldCheck, iconColor: 'text-violet-600', iconBg: 'bg-violet-100/90', moduleKey: 'admin_users' },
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
      <div className="px-5 py-4 border-b border-blue-200/70 flex items-center justify-between">
        <div>
          <div className="text-base font-bold tracking-tight text-slate-900">
            {locale === 'vi' ? 'Cổng Xuất Nhập Khẩu WSV' : 'WSV Shipping Portal'}
          </div>
          <div className="text-[11px] text-slate-500 mt-0.5">
            {locale === 'vi' ? 'Hệ thống quản lý 8 phân hệ' : '8-Module Logistics Workspace'}
          </div>
        </div>
        {isMobile && (
          <button
            onClick={() => setMobileOpen(false)}
            className="p-1.5 rounded-lg text-slate-500 hover:text-slate-900 hover:bg-blue-100/70"
            aria-label={locale === 'vi' ? 'Đóng menu' : 'Close menu'}
          >
            <X className="w-5 h-5" />
          </button>
        )}
      </div>

      <nav className="flex-1 overflow-y-auto py-3 px-2.5 space-y-1">
        {loading ? (
          <div className="px-3 py-2 text-xs text-slate-500">{t('common.loading')}</div>
        ) : (
          visibleModules.map((m) => {
            const Icon = m.icon;
            const active = pathname === m.href;
            return (
              <Link
                key={m.href}
                href={m.href}
                onClick={() => isMobile && setMobileOpen(false)}
                className={`flex items-center gap-2.5 px-3 py-2 rounded-xl text-sm transition-all ${
                  active
                    ? 'bg-blue-600 text-white shadow-md shadow-blue-600/20'
                    : 'text-slate-700 hover:bg-white/75 hover:text-slate-900'
                }`}
              >
                <span
                  className={`w-7 h-7 rounded-lg flex items-center justify-center shrink-0 transition ${
                    active ? 'bg-white/20 text-white' : `${m.iconBg} ${m.iconColor}`
                  }`}
                >
                  <Icon className="w-4 h-4" />
                </span>
                <div className="min-w-0 leading-tight">
                  <div className="font-semibold truncate text-[13px]">{t(m.labelKey)}</div>
                  <div className={`text-[10px] truncate mt-0.5 ${active ? 'text-blue-100' : 'text-slate-500'}`}>
                    {locale === 'vi' ? m.descVi : m.descEn}
                  </div>
                </div>
              </Link>
            );
          })
        )}
      </nav>

      <div className="px-4 py-3 border-t border-blue-200/70 space-y-2.5 bg-white/30">
        <div className="flex items-center justify-between gap-2">
          <span className="flex items-center gap-1.5 text-[11px] font-medium text-slate-600">
            <Globe className="w-3.5 h-3.5 text-blue-600" />
            {locale === 'vi' ? 'Ngôn ngữ' : 'Language'}
          </span>
          <div className="inline-flex rounded-lg bg-white/80 p-0.5 border border-blue-200/80 shadow-xs">
            <button
              type="button"
              onClick={() => setLocale('vi')}
              className={`px-2 py-0.5 text-[10px] font-semibold rounded-md transition ${
                locale === 'vi' ? 'bg-blue-600 text-white shadow-xs' : 'text-slate-500 hover:text-slate-900'
              }`}
            >
              VI
            </button>
            <button
              type="button"
              onClick={() => setLocale('en')}
              className={`px-2 py-0.5 text-[10px] font-semibold rounded-md transition ${
                locale === 'en' ? 'bg-blue-600 text-white shadow-xs' : 'text-slate-500 hover:text-slate-900'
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
        className="md:hidden fixed top-3 left-3 z-40 p-2 rounded-xl bg-white/90 text-slate-700 shadow-md border border-blue-200 hover:bg-blue-50 backdrop-blur-sm"
        aria-label={locale === 'vi' ? 'Mở menu' : 'Open menu'}
      >
        <Menu className="w-5 h-5" />
      </button>

      {mobileOpen && (
        <div className="md:hidden fixed inset-0 z-50 flex">
          <div
            className="fixed inset-0 bg-slate-900/30 backdrop-blur-[2px]"
            onClick={() => setMobileOpen(false)}
          />
          <aside className="relative z-10 w-64 max-w-[80vw] bg-gradient-to-b from-[#eff6ff] via-[#e8f1ff] to-[#e0ecff] text-slate-800 flex flex-col h-full shadow-2xl border-r border-blue-200/80">
            {renderMenuContent(true)}
          </aside>
        </div>
      )}

      <aside className="hidden md:flex w-64 shrink-0 bg-gradient-to-b from-[#eff6ff] via-[#e8f1ff] to-[#e0ecff] text-slate-800 flex-col min-h-screen border-r border-blue-200/80 sticky top-0 h-screen">
        {renderMenuContent(false)}
      </aside>
      <LoadPlanDeadlineAlert mode="popup" />
    </>
  );
}
