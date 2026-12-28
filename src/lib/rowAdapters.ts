export interface NormalizedLoadPlanRow {
  invoice_no: string;
  quantity_prs: number;
  ctns: number;
  nw_kgs: number;
  gw_kgs: number;
  cbm: number;
  destination_country: string;
  place_of_delivery: string;
  vessel_flight_no: string;
  vessel_flight_etd: string;
  shipment_method: string;
  shipment_status: string;
  factory_po_number: string;
  po_number: string;
  raw: Record<string, any>;
}

const str = (v: unknown): string => (v === null || v === undefined ? '' : String(v).trim());
const num = (v: unknown): number => {
  if (typeof v === 'number' && Number.isFinite(v)) return v;
  const parsed = Number(String(v ?? '').replace(/,/g, '').trim());
  return Number.isFinite(parsed) ? parsed : 0;
};

/**
 * Chuan hoa 1 dong du lieu tu load_plan_state.rows ve dung bo ten cot chuan.
 * Dùng chung cho Dashboard, Load Plan, Equipment Inspection (EIR) va Shipping Documents.
 */
export function normalizeLoadPlanRow(r: Record<string, any> | null | undefined): NormalizedLoadPlanRow {
  const row = r ?? {};
  return {
    invoice_no: str(row.invoice_no ?? row.invoice_number ?? row.inv_no),
    quantity_prs: num(row.quantity_prs ?? row.qty ?? row.quantity ?? row.order_qty),
    ctns: num(row.ctns ?? row.carton_qty ?? row.total_ctns),
    nw_kgs: num(row.nw_kgs ?? row.nw ?? row.net_weight),
    gw_kgs: num(row.gw_kgs ?? row.gw ?? row.gross_weight),
    cbm: num(row.cbm ?? row.total_cbm),
    destination_country: str(row.destination_country ?? row.country),
    place_of_delivery: str(
      row.place_of_delivery ??
      row.destination_country ??
      row.country ??
      row.final_destination ??
      row.pod ??
      row.port_of_discharge
    ),
    vessel_flight_no: str(
      row.vessel_flight_no ??
      row.vessel_or_flight_no ??
      row['Vessel or Flight no.'] ??
      row.vessel_no ??
      row.flight_no ??
      row.vessel
    ),
    vessel_flight_etd: str(
      row.vessel_flight_etd ??
      row.vessel_or_flight_etd ??
      row['Vessel or Flight ETD'] ??
      row.vessel_etd ??
      row.etd
    ),
    shipment_method: str(row.shipment_method ?? row.mos ?? row.shipping_mode ?? row.mode),
    shipment_status: str(row.shipment_status ?? row.status),
    factory_po_number: str(row.factory_po_number ?? row.factory_po),
    po_number: str(row.po_number ?? row.po),
    raw: row,
  };
}
