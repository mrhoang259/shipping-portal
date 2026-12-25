// src/lib/auditLogger.ts
import { supabase } from '@/lib/supabase';

export type AuditModule =
  | 'auth'
  | 'load_plan'
  | 'orders_summary'
  | 'packing_list'
  | 'delivery_note'
  | 'equipment_inspection'
  | 'seal_verification'
  | 'shipment_tracking'
  | 'admin_users'
  | 'system';

export type AuditAction =
  | 'login'
  | 'logout'
  | 'insert'
  | 'update'
  | 'delete'
  | 'archive'
  | 'unarchive'
  | 'edit_cell'
  | 'bulk_edit'
  | 'import'
  | 'create'
  | 'create_load_plan'
  | 'save_state'
  | 'permission_change';

export interface AuditLogPayload {
  module?: AuditModule;
  action: AuditAction;
  targetRef?: string;
  fieldName?: string;
  oldValue?: unknown;
  newValue?: unknown;
  details?: Record<string, unknown>;
}

export async function logSystemAudit(payload: AuditLogPayload): Promise<void> {
  try {
    const { data: userData } = await supabase.auth.getUser();
    const userEmail = userData?.user?.email ?? 'unknown';

    await supabase.from('load_plan_audit_logs').insert({
      module: payload.module ?? 'system',
      user_email: userEmail,
      action: payload.action,
      target_ref: payload.targetRef ?? null,
      field_name: payload.fieldName ?? null,
      old_value:
        payload.oldValue === undefined || payload.oldValue === null
          ? null
          : String(payload.oldValue),
      new_value:
        payload.newValue === undefined || payload.newValue === null
          ? null
          : String(payload.newValue),
      details: payload.details ?? {},
    });
  } catch (err) {
    console.warn('Audit log skipped:', err);
  }
}

export async function logLoadPlanAudit(payload: Omit<AuditLogPayload, 'module'>): Promise<void> {
  return logSystemAudit({ ...payload, module: 'load_plan' });
}