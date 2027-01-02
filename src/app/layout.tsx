import AuthAuditListener from '@/components/AuthAuditListener';
import type { Metadata } from 'next';
import './globals.css';
import Sidebar from '@/components/Sidebar';
import { AuthProvider } from '@/components/AuthProvider';
import { LanguageProvider } from '@/components/LanguageProvider';
import { UserHeaderBadge } from '@/components/UserHeaderBadge';

export const metadata: Metadata = {
  title: 'WSV Shipping Portal',
  description: 'Hệ thống quản lý Shipping 8 phân hệ',
};

export default function RootLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <html lang="vi">
            <body
        className="text-slate-800 antialiased min-h-screen"
        style={{
          background:
            'radial-gradient(circle at 88% 12%, rgba(147, 197, 253, 0.28) 0%, transparent 40%), linear-gradient(to left, #dbeafe 0%, #eff6ff 45%, #f8fafc 100%)',
        }}
      >
        <LanguageProvider>
          <AuthProvider>
            <div className="flex min-h-screen">
              <Sidebar />
              <main className="flex-1 min-w-0 overflow-x-hidden">
                <UserHeaderBadge />
                <AuthAuditListener />
                {children}
              </main>
            </div>
          </AuthProvider>
        </LanguageProvider>
      </body>
    </html>
  );
}
