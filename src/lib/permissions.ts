export type PermissionAction = 'view' | 'create' | 'edit' | 'delete' | 'lock' | 'export';

export type ModuleKey =
  | 'dashboard'
  | 'orders_summary'
  | 'load_plan'
  | 'packing_list'
  | 'shipping_documents'
  | 'eir'
  | 'eir_template'
  | 'delivery_note'
  | 'payment_tracking'
  | 'admin_users';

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

export interface ModuleDefinition {
  key: ModuleKey;
  label: string;
  actions: PermissionAction[];
}

export const PERMISSION_MODULES: ModuleDefinition[] = [
  { key: 'dashboard', label: 'Dashboard (Thống kê)', actions: ['view', 'export'] },
  { key: 'orders_summary', label: '1. Orders Summary', actions: ['view', 'create', 'edit', 'delete', 'export'] },
  { key: 'load_plan', label: '2. Load Plan', actions: ['view', 'create', 'edit', 'delete', 'export'] },
  { key: 'packing_list', label: '3. Packing List', actions: ['view', 'create', 'edit', 'delete', 'export'] },
  { key: 'shipping_documents', label: '4. Shipping Documents', actions: ['view', 'create', 'edit', 'delete', 'export'] },
  { key: 'eir', label: '5. Equipment Inspection (EIR)', actions: ['view', 'create', 'edit', 'delete', 'lock', 'export'] },
  { key: 'eir_template', label: 'Cấu hình Template EIR', actions: ['view', 'edit'] },
  { key: 'delivery_note', label: '6. Delivery Note', actions: ['view', 'create', 'edit', 'delete', 'export'] },
  { key: 'payment_tracking', label: '7. Payment Tracking', actions: ['view', 'create', 'edit', 'delete', 'export'] },
  { key: 'admin_users', label: '8. Quản lý User & Phân quyền', actions: ['view', 'create', 'edit', 'delete', 'lock'] },
];

export const ACTION_LABELS: Record<PermissionAction, string> = {
  view: 'Xem',
  create: 'Tạo mới',
  edit: 'Sửa',
  delete: 'Xóa',
  lock: 'Khóa / Mở',
  export: 'Xuất file',
};
