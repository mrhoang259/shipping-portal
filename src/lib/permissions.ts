export type PermissionAction =
  | 'view'
  | 'create'
  | 'edit'
  | 'bulk_edit'
  | 'archive'
  | 'delete'
  | 'lock'
  | 'export'
  | 'import_total_balance'
  | 'load_invoice'
  | 'sync_shipped'
  | 'load_packing_data'
  | 'move_status'
  | 'export_excel'
  | 'export_csv'
  | 'export_pdf'
  | 'export_pdf_signed'
  | 'export_final'
  | 'export_shipment_report'
  | 'export_shipment_schedule'
  | 'export_weekly_plan'
  | 'export_shipment_details'
  | 'import_asp'
  | 'export_asp_tracking'
  | 'sync_eir_truck_seal'
  | 'manage_eir_signoff'
  | 'sync_ls'
  | 'sync_asp'
  | 'view_sync_alerts'
  | 'create_load_plan'
  | 'export_details'
  | 'config_eir_lock_days'
  | 'scan_out'
  | 'scan_in'
  | 'print_qr'
  | 'print_barcode';

export type ModuleKey =
  | 'dashboard'
  | 'orders_summary'
  | 'load_plan'
  | 'packing_list'
  | 'shipping_documents'
  | 'eir'
  | 'eir_template'
  | 'shipment_tracking'
  | 'delivery_note'
  | 'seal_verification'
  | 'payment_tracking'
  | 'forecast'
  | 'carton_in_out'
  | 'admin_users'
  | 'audit_logs'
  | 'system_usage';

export type PermissionsMap = Partial<
  Record<ModuleKey, Partial<Record<PermissionAction, boolean>>>
>;

export interface Department {
  code: string;
  name: string;
  description: string;
  default_permissions: PermissionsMap;
}

export interface UserProfile {
  id: string;
  email: string;
  full_name: string;
  department_code: string;
  is_active: boolean;
  permissions: PermissionsMap;
}

export const INTERNAL_EMAIL_DOMAIN = 'sungshinvn.com';

export function normalizeLoginEmail(input: string): string {
  const clean = input.trim().toLowerCase();
  if (!clean) return '';
  return clean.includes('@') ? clean : `${clean}@${INTERNAL_EMAIL_DOMAIN}`;
}

export interface ActionItem {
  key: PermissionAction;
  label: string;
}

export interface ModuleDefinition {
  key: ModuleKey;
  label: string;
  actions: PermissionAction[];
  actionItems: ActionItem[];
}

export const PERMISSION_MODULES: ModuleDefinition[] = [
  {
    key: 'dashboard',
    label: 'Dashboard (Thống kê)',
    actions: ['view', 'export'],
    actionItems: [
      { key: 'view', label: 'Xem thống kê Dashboard' },
      { key: 'export', label: 'Xuất file báo cáo' },
    ],
  },
  {
    key: 'orders_summary',
    label: '1. Orders Summary',
    actions: [
      'view',
      'import_total_balance',
      'load_invoice',
      'sync_shipped',
      'load_packing_data',
      'edit',
      'bulk_edit',
      'move_status',
      'delete',
      'export_excel',
      'export_csv',
    ],
    actionItems: [
      { key: 'view', label: 'Xem danh sách & lọc / tìm kiếm' },
      { key: 'import_total_balance', label: 'Import Total Balance' },
      { key: 'load_invoice', label: 'Load Invoice' },
      { key: 'sync_shipped', label: 'Sync Shipped' },
      { key: 'load_packing_data', label: 'Load Packing Data' },
      { key: 'edit', label: 'Sửa ô trực tiếp & Lưu popup PO' },
      { key: 'bulk_edit', label: 'Bulk Edit (sửa hàng loạt)' },
      { key: 'move_status', label: 'Chuyển trạng thái (Shipped / Summary / Cancelled)' },
      { key: 'delete', label: 'Xóa dòng' },
      { key: 'export_excel', label: 'Export Excel (.xlsx)' },
      { key: 'export_csv', label: 'Export CSV' },
    ],
  },
  {
    key: 'load_plan',
    label: '2. Load Plan',
    actions: [
      'view',
      'create',
      'edit',
      'bulk_edit',
      'sync_eir_truck_seal',
      'archive',
      'delete',
      'export_final',
      'export_shipment_report',
      'export_shipment_schedule',
      'export_weekly_plan',
      'export_shipment_details', 'sync_ls', 'view_sync_alerts', 'create_load_plan'],
    actionItems: [
      { key: 'view', label: 'Xem bảng & lọc / tìm kiếm' },
      { key: 'create', label: 'Import Final Load Plan (.xlsx)' },
      { key: 'edit', label: 'Sửa ô & Copy thông tin Shipment cho các PO' },
      { key: 'bulk_edit', label: 'Bulk Edit đồng loạt (69 cột)' },
      { key: 'sync_eir_truck_seal', label: 'Đồng bộ & sửa Cont/Truck no., Seal no. từ EIR' },
      { key: 'archive', label: 'Lưu trữ / Khôi phục' },
      { key: 'delete', label: 'Xóa dòng' },
      { key: 'export_final', label: 'Xuất Final Load Plan (.xlsx)' },
      { key: 'export_shipment_report', label: 'Xuất 01. Shipment report' },
      { key: 'export_shipment_schedule', label: 'Xuất 02. Shipment schedule' },
      { key: 'export_weekly_plan', label: 'Xuất 03. Weekly loading plan' },
      { key: 'export_shipment_details', label: 'Xuất 04. Shipment details' },
      { key: 'sync_ls', label: 'Đồng bộ / bật-tắt SYNC (LightSpray)' },
      { key: 'view_sync_alerts', label: 'Xem cảnh báo quá hạn SYNC (> 2 ngày)' },
      { key: 'create_load_plan', label: 'Tạo Load Plan' },
    ],
  },
  {
    key: 'packing_list',
    label: '3. Packing List',
    actions: ['view', 'create', 'edit', 'archive', 'delete', 'export', 'export_details'],
    actionItems: [
      { key: 'view', label: 'Xem danh sách & Preview' },
      { key: 'create', label: '+ Upload Packing List' },
      { key: 'archive', label: 'Lưu trữ / Khôi phục' },
      { key: 'delete', label: 'Xóa hàng loạt' },
      { key: 'export', label: 'Tải về file Excel gốc' },
      { key: 'export_details', label: 'Xuất PKL chi tiết (Convert PKL Details)' },
    ],
  },
  {
    key: 'shipping_documents',
    label: '4. Shipping Documents',
    actions: ['view', 'create', 'edit', 'delete', 'export', 'export_pdf', 'export_pdf_signed'],
    actionItems: [
      { key: 'view', label: 'Xem chứng từ & lọc Shipped / ẩn Invoice đã tạo' },
      { key: 'create', label: 'Tạo chứng từ (multi-PO, merge mix-size) / Upload' },
      { key: 'edit', label: 'Sửa chứng từ & đồng bộ trường từ Load Plan' },
      { key: 'delete', label: 'Xóa chứng từ (bắt buộc nhập lý do)' },
      { key: 'export', label: 'Xuất Excel (print area động) / Tải về' },
      { key: 'export_pdf', label: 'Xuất PDF (không chữ ký)' },
      { key: 'export_pdf_signed', label: 'Xuất PDF (kèm chữ ký / mộc)' },
    ],
  },
  {
    key: 'eir',
    label: '5. Equipment Inspection (EIR)',
    actions: ['view', 'create', 'edit', 'lock', 'delete', 'export'],
    actionItems: [
      { key: 'view', label: 'Xem danh sách, Preview & Copy Link' },
      { key: 'create', label: '+ Tạo báo cáo mới' },
      { key: 'edit', label: 'Edit / Lưu Draft & Completed' },
      { key: 'lock', label: 'Lock / Unlock báo cáo' },
      { key: 'delete', label: 'Delete báo cáo' },
      { key: 'export', label: 'Print / PDF' },
    ],
  },
  {
    key: 'eir_template',
    label: 'Cấu hình Template EIR',
    actions: ['view', 'edit'],
    actionItems: [
      { key: 'view', label: 'Xem tên Template hiện tại' },
      { key: 'edit', label: 'Import Template (.xlsx)' },
    ],
  },
  {
    key: 'shipment_tracking',
    label: 'Shipment Tracking (Theo dõi giao hàng)',
    actions: ['view', 'create', 'delete', 'export', 'import_asp', 'sync_asp', 'view_sync_alerts'],
    actionItems: [
      { key: 'view', label: 'Xem tiến độ giao hàng (đa khách hàng)' },
      { key: 'create', label: 'Thêm khách hàng mới (+ Add Customer)' },
      { key: 'delete', label: 'Xóa khách hàng (yêu cầu mật khẩu Admin)' },
      { key: 'export', label: 'Xuất file Tango Balance Order' },
      { key: 'import_asp', label: 'Import file thực xuất Shipment File (.xlsx)' },
      { key: 'sync_asp', label: 'Đồng bộ / bật-tắt SYNC (ASP)' },
      { key: 'view_sync_alerts', label: 'Xem cảnh báo quá hạn SYNC (> 2 ngày)' },
    ],
  },
  {
    key: 'delivery_note',
    label: '6. Delivery Note',
    actions: ['view', 'create', 'edit', 'delete', 'export'],
    actionItems: [
      { key: 'view', label: 'Xem lịch sử DN, DN nháp & Preview A4' },
      { key: 'create', label: 'Dò Invoice (SS) & Lưu nháp / Tạo phiếu mới' },
      { key: 'edit', label: 'Chỉnh sửa phiếu DN cũ & Lưu nháp' },
      { key: 'delete', label: 'Xóa DN nháp / Hủy phiếu Issued (bắt buộc nhập lý do, giữ vết số DN)' },
      { key: 'export', label: 'Xuất phiếu Excel (A4 ngang) / PDF / In' },
    ],
  },
  {
    key: 'seal_verification',
    label: 'Seal Verification',
    actions: ['view', 'create', 'edit', 'export'],
    actionItems: [
      { key: 'view', label: 'Xem danh sách & dashboard seal' },
      { key: 'create', label: 'Upload file Excel danh sách seal' },
      { key: 'edit', label: 'Transfer seal / Đồng bộ Load Plan & EIR' },
      { key: 'export', label: 'Xuất báo cáo Excel' },
    ],
  },
  {
    key: 'payment_tracking',
    label: '7. Payment Tracking',
    actions: ['view', 'export'],
    actionItems: [
      { key: 'view', label: 'Xem bảng theo dõi thanh toán & bộ lọc' },
      { key: 'export', label: 'Export Excel báo cáo thanh toán' },
    ],
  },
  {
    key: 'forecast',
    label: 'Orders Forecast (Dự báo đơn hàng)',
    actions: ['view', 'create', 'edit', 'delete', 'export'],
    actionItems: [
      { key: 'view', label: 'Xem danh sách & lọc Orders Forecast' },
      { key: 'create', label: 'Tạo / Import file Forecast' },
      { key: 'edit', label: 'Chỉnh sửa dữ liệu Forecast' },
      { key: 'delete', label: 'Xóa dòng / bản ghi Forecast' },
      { key: 'export', label: 'Xuất file Excel / báo cáo' },
    ],
  },
  {
    key: 'carton_in_out',
    label: 'Carton Label & In-Out Scan',
    actions: ['view', 'create', 'export_pdf', 'print_qr', 'print_barcode', 'scan_out', 'scan_in'],
    actionItems: [
      { key: 'view', label: 'Xem danh sách PO & bảng QR chi tiết' },
      { key: 'create', label: 'Import Data từ Packing List / Upload Excel (ghi đè hoặc bỏ qua PO trùng)' },
      { key: 'export_pdf', label: 'Preview & In / Export PDF tem QR / Barcode' },
      { key: 'print_qr', label: 'Chọn & In tem QR Code' },
      { key: 'print_barcode', label: 'Chọn & In tem Barcode (Code 128)' },
      { key: 'scan_out', label: 'Quét xuất kho (Tab Scan Out)' },
      { key: 'scan_in', label: 'Quét nhập kho (Tab Scan In)' },
    ],
  },
  {
    key: 'admin_users',
    label: '8. Quản lý User & Phân quyền',
    actions: ['view', 'create', 'edit', 'lock', 'delete', 'manage_eir_signoff', 'config_eir_lock_days'],
    actionItems: [
      { key: 'view', label: 'Xem danh sách User & Phòng ban' },
      { key: 'create', label: 'Tạo tài khoản mới' },
      { key: 'edit', label: 'Sửa tên & phân quyền' },
      { key: 'lock', label: 'Khóa / Mở khóa (Disable/Enable)' },
      { key: 'delete', label: 'Xóa tài khoản' },
      { key: 'manage_eir_signoff', label: 'Quản lý danh sách ký xác nhận EIR (Sign-off Presets)' },
      { key: 'config_eir_lock_days', label: 'Cấu hình số ngày khóa EIR' },
    ],
  },
  {
    key: 'audit_logs',
    label: '9. Nhật ký hệ thống (Audit Logs)',
    actions: ['view', 'export'],
    actionItems: [
      { key: 'view', label: 'Xem lịch sử thao tác hệ thống' },
      { key: 'export', label: 'Xuất file log' },
    ],
  },
  {
    key: 'system_usage',
    label: '10. Thống kê sử dụng (System Usage)',
    actions: ['view'],
    actionItems: [
      { key: 'view', label: 'Xem thống kê lưu lượng & sử dụng hệ thống' },
    ],
  },
];

export const ACTION_LABELS: Record<PermissionAction, string> = {
  view: 'Xem',
  create: 'Tạo mới',
  edit: 'Sửa',
  bulk_edit: 'Bulk Edit (sửa hàng loạt)',
  archive: 'Lưu trữ / Khôi phục',
  delete: 'Xóa',
  lock: 'Khóa / Mở',
  export: 'Xuất file',
  import_total_balance: 'Import Total Balance',
  load_invoice: 'Load Invoice',
  sync_shipped: 'Sync Shipped',
  load_packing_data: 'Load Packing Data',
  move_status: 'Chuyển trạng thái',
  export_excel: 'Export Excel',
  export_csv: 'Export CSV',
  export_pdf: 'Xuất PDF (không chữ ký)',
  export_pdf_signed: 'Xuất PDF (kèm chữ ký / mộc)',
  export_final: 'Xuất Final Load Plan',
  export_shipment_report: 'Xuất 01. Shipment report',
  export_shipment_schedule: 'Xuất 02. Shipment schedule',
  export_weekly_plan: 'Xuất 03. Weekly loading plan',
  export_shipment_details: 'Xuất 04. Shipment details',
  import_asp: 'Import Shipment File',
  export_asp_tracking: 'Xuất Tango Balance Order',
  sync_eir_truck_seal: 'Đồng bộ Cont/Truck & Seal (EIR)',
  manage_eir_signoff: 'Quản lý ký xác nhận EIR',
  config_eir_lock_days: 'Cấu hình số ngày khóa EIR',
  sync_ls: 'Đồng bộ / bật-tắt SYNC (LightSpray)',
  sync_asp: 'Đồng bộ / bật-tắt SYNC (ASP)',
  view_sync_alerts: 'Xem cảnh báo quá hạn SYNC (> 2 ngày)',
  create_load_plan: 'Tạo Load Plan',
  export_details: 'Xuất PKL chi tiết',
  scan_out: 'Quét xuất kho (Scan Out)',
  scan_in: 'Quét nhập kho (Scan In)',
  print_qr: 'Chọn & In tem QR Code',
  print_barcode: 'Chọn & In tem Barcode (Code 128)',
};
