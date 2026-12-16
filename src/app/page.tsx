"use client";

import React, { useState } from "react";
import {
  FileSpreadsheet,
  Package,
  Truck,
  FileText,
  BarChart3,
  ClipboardCheck,
  Receipt,
  CreditCard,
  LayoutDashboard,
  CheckCircle2,
  ArrowRight,
} from "lucide-react";

const MODULES = [
  {
    id: "summary",
    step: "Phần 1",
    name: "Order Summary",
    description: "Import file Excel từ khách hàng, chuẩn hóa dữ liệu và tạo file Summary đơn hàng.",
    icon: FileSpreadsheet,
    status: "Sẵn sàng tích hợp VBA",
  },
  {
    id: "packing-list",
    step: "Phần 2",
    name: "Packing List",
    description: "Tạo Packing List tự động từ Summary theo logic riêng của từng loại đơn hàng.",
    icon: Package,
    status: "Chờ tích hợp",
  },
  {
    id: "load-plan",
    step: "Phần 3",
    name: "Load Plan",
    description: "Lập kế hoạch đóng hàng (Load Plan) từ dữ liệu Summary Orders và Packing List.",
    icon: Truck,
    status: "Chờ tích hợp",
  },
  {
    id: "shipping-docs",
    step: "Phần 4",
    name: "Shipping Docs (INV - PL)",
    description: "Xuất bộ chứng từ Invoice & Packing List theo template chuẩn của nhà máy.",
    icon: FileText,
    status: "Chờ tích hợp",
  },
  {
    id: "reports",
    step: "Phần 5",
    name: "Load Plan Reports",
    description: "Xuất các mẫu báo cáo từ Load Plan phục vụ từng bộ phận và mục đích khác nhau.",
    icon: BarChart3,
    status: "Chờ tích hợp",
  },
  {
    id: "inspection",
    step: "Phần 6",
    name: "Equipment Inspection",
    description: "Lập và xuất báo cáo kiểm tra tình trạng container / phương tiện vận tải.",
    icon: ClipboardCheck,
    status: "Chờ tích hợp",
  },
  {
    id: "delivery-note",
    step: "Phần 7",
    name: "Delivery Note",
    description: "Tạo phiếu giao hàng (Delivery Note) tự động từ dữ liệu xuất hàng.",
    icon: Receipt,
    status: "Chờ tích hợp",
  },
  {
    id: "payment",
    step: "Phần 8",
    name: "Payment Tracking",
    description: "Theo dõi tình trạng thanh toán, công nợ và đối chiếu chứng từ của khách hàng.",
    icon: CreditCard,
    status: "Chờ tích hợp",
  },
];

export default function ShippingPortal() {
  const [activeTab, setActiveTab] = useState<string>("dashboard");

  const currentModule = MODULES.find((m) => m.id === activeTab);

  return (
    <div className="flex h-screen bg-slate-50 text-slate-800 font-sans">
      {/* MENU BÊN TRÁI (SIDEBAR) */}
      <aside className="w-72 bg-slate-900 text-slate-100 flex flex-col shadow-lg">
        <div className="p-5 border-b border-slate-800">
          <div className="flex items-center gap-2.5">
            <div className="bg-blue-600 p-2 rounded-lg">
              <Truck className="w-5 h-5 text-white" />
            </div>
            <div>
              <h1 className="font-bold text-base tracking-wide text-white">
                SHIPPING PORTAL
              </h1>
              <p className="text-xs text-slate-400">Hệ thống quản lý & chứng từ</p>
            </div>
          </div>
        </div>

        <nav className="flex-1 overflow-y-auto p-3 space-y-1">
          <button
            onClick={() => setActiveTab("dashboard")}
            className={`w-full flex items-center gap-3 px-3 py-2.5 rounded-lg text-sm font-medium transition-colors ${
              activeTab === "dashboard"
                ? "bg-blue-600 text-white"
                : "text-slate-300 hover:bg-slate-800 hover:text-white"
            }`}
          >
            <LayoutDashboard className="w-4 h-4 shrink-0" />
            <span>Tổng quan quy trình</span>
          </button>

          <div className="pt-3 pb-1 px-3 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
            8 Phân hệ nghiệp vụ
          </div>

          {MODULES.map((mod) => {
            const Icon = mod.icon;
            const isActive = activeTab === mod.id;
            return (
              <button
                key={mod.id}
                onClick={() => setActiveTab(mod.id)}
                className={`w-full flex items-center justify-between px-3 py-2.5 rounded-lg text-sm transition-colors ${
                  isActive
                    ? "bg-blue-600 text-white font-medium"
                    : "text-slate-300 hover:bg-slate-800 hover:text-white"
                }`}
              >
                <div className="flex items-center gap-3 truncate">
                  <Icon className="w-4 h-4 shrink-0" />
                  <span className="truncate">{mod.name}</span>
                </div>
                <span
                  className={`text-[10px] px-1.5 py-0.5 rounded ${
                    isActive
                      ? "bg-blue-500 text-white"
                      : "bg-slate-800 text-slate-400"
                  }`}
                >
                  {mod.step.replace("Phần ", "#")}
                </span>
              </button>
            );
          })}
        </nav>

        <div className="p-4 border-t border-slate-800 text-xs text-slate-400 flex items-center justify-between">
          <span>Phiên bản khung v1.0</span>
          <span className="flex items-center gap-1 text-emerald-400">
            <span className="w-2 h-2 rounded-full bg-emerald-400"></span> Online
          </span>
        </div>
      </aside>

      {/* KHU VỰC LÀM VIỆC CHÍNH */}
      <main className="flex-1 flex flex-col overflow-hidden">
        <header className="h-16 bg-white border-b border-slate-200 px-8 flex items-center justify-between shrink-0">
          <div>
            <h2 className="text-lg font-semibold text-slate-800">
              {activeTab === "dashboard"
                ? "Tổng quan Hệ thống Quản lý Shipping"
                : `${currentModule?.step}: ${currentModule?.name}`}
            </h2>
          </div>
          <div className="text-sm text-slate-500">
            Team Workspace • Multi-user Ready
          </div>
        </header>

        <div className="flex-1 overflow-y-auto p-8">
          {activeTab === "dashboard" ? (
            <div className="max-w-5xl mx-auto space-y-6">
              <div className="bg-white p-6 rounded-xl border border-slate-200 shadow-sm">
                <h3 className="text-base font-semibold text-slate-800 mb-2">
                  Chào mừng đến với Hệ thống Quản lý Đơn hàng & Chứng từ Shipping
                </h3>
                <p className="text-sm text-slate-600 leading-relaxed">
                  Toàn bộ 8 quy trình xử lý file Excel VBA được hợp nhất tại đây để cả team cùng thao tác, đồng bộ dữ liệu theo thời gian thực và xuất chứng từ chuẩn form nhà máy. Chọn một phân hệ bên dưới hoặc ở thanh menu bên trái để bắt đầu.
                </p>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                {MODULES.map((mod) => {
                  const Icon = mod.icon;
                  return (
                    <div
                      key={mod.id}
                      onClick={() => setActiveTab(mod.id)}
                      className="bg-white p-5 rounded-xl border border-slate-200 hover:border-blue-400 hover:shadow-md transition-all cursor-pointer group flex flex-col justify-between"
                    >
                      <div>
                        <div className="flex items-center justify-between mb-3">
                          <div className="flex items-center gap-2.5">
                            <div className="p-2 bg-blue-50 text-blue-600 rounded-lg group-hover:bg-blue-600 group-hover:text-white transition-colors">
                              <Icon className="w-5 h-5" />
                            </div>
                            <div>
                              <span className="text-xs font-semibold text-blue-600 uppercase">
                                {mod.step}
                              </span>
                              <h4 className="font-semibold text-slate-800">
                                {mod.name}
                              </h4>
                            </div>
                          </div>
                          <ArrowRight className="w-4 h-4 text-slate-400 group-hover:text-blue-600 group-hover:translate-x-1 transition-all" />
                        </div>
                        <p className="text-sm text-slate-600 mb-4">
                          {mod.description}
                        </p>
                      </div>
                      <div className="flex items-center gap-1.5 text-xs text-slate-500 pt-3 border-t border-slate-100">
                        <CheckCircle2 className="w-3.5 h-3.5 text-slate-400" />
                        <span>Trạng thái: {mod.status}</span>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          ) : (
            <div className="max-w-4xl mx-auto bg-white p-8 rounded-xl border border-slate-200 shadow-sm text-center space-y-4">
              {currentModule && (
                <>
                  <div className="w-12 h-12 bg-blue-50 text-blue-600 rounded-xl flex items-center justify-center mx-auto">
                    <currentModule.icon className="w-6 h-6" />
                  </div>
                  <h3 className="text-xl font-bold text-slate-800">
                    {currentModule.step}: {currentModule.name}
                  </h3>
                  <p className="text-sm text-slate-600 max-w-lg mx-auto">
                    {currentModule.description}
                  </p>
                  <div className="pt-4">
                    <span className="inline-block px-4 py-2 bg-amber-50 text-amber-700 border border-amber-200 rounded-lg text-xs font-medium">
                      Khung giao diện đã sẵn sàng — Chờ nạp logic & template Excel
                    </span>
                  </div>
                </>
              )}
            </div>
          )}
        </div>
      </main>
    </div>
  );
}