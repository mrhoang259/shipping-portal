import { createClient } from '@supabase/supabase-js';

const supabaseUrl = process.env.NEXT_PUBLIC_SUPABASE_URL!;
const supabaseAnonKey = process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY!;

export const supabase = createClient(supabaseUrl, supabaseAnonKey);

export const SIZE_COLUMNS = [
  '3', '3.5', '4', '4.5', '5', '5.5', '6', '6.5', '7', '7.5',
  '8', '8.5', '9', '9.5', '10', '10.5', '11', '11.5', '12', '12.5', '13.5', '14'
];

export interface ShippingRecord {
  id?: number;
  factory_po_number: string;
  customer_po_number: string | null;
  swed_month: string | null;
  invoice_number: string | null;
  invoice_date: string | null;
  buyer_item_number: string | null;
  color_description: string | null;
  destination_country: string | null;
  warehouse_code: string | null;
  shipment_method: string | null;
  style_description: string | null;
  gender: string | null;
  order_type: string | null;
  sizes: Record<string, number>;
  quantity_prs: number;
  ctns: number | null;
  nw_kgs: number | null;
  gw_kgs: number | null;
  cbm: number | null;
  crd: string | null;
  ship_window_end_date: string | null;
  actual_ship_date: string | null;
  unit_price_usd: number;
  extra_cost_usd: number;
  received_amount_usd: number;
  payment_status: string | null;
  hts_code: string | null;
  season: string | null;
  po_category: string | null;
  vendor_name: string;
  buyer_name: string | null;
  final_destination_nxs: string | null;
  old_swed: string | null;
  remark: string | null;
  order_receive_date?: string | null;
  updated_at?: string | null;
}

export function calcTotalFob(row: ShippingRecord): number {
  return Number(((row.quantity_prs || 0) * (row.unit_price_usd || 0)).toFixed(2));
}

export function calcNexusInvoice(row: ShippingRecord): number {
  return Number((calcTotalFob(row) + (row.extra_cost_usd || 0)).toFixed(2));
}