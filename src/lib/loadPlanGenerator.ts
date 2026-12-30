import ExcelJS from 'exceljs';
export interface SourceOrderRow {
  id?: string | number;
  po_number?: string | null;
  factory_po_number?: string | null;
  buyer_item_number?: string | null;
  color_description?: string | null;
  destination_country?: string | null;
  warehouse_code?: string | null;
  shipment_method?: string | null;
  style_description?: string | null;
  gender?: string | null;
  order_type?: string | null;
  po_category?: string | null;
  quantity_prs?: number | string | null;
  ctns?: number | string | null;
  nw_kgs?: number | string | null;
  gw_kgs?: number | string | null;
  cbm?: number | string | null;
  rtd?: string | null;
  cargo_ready_date?: string | null;
  est_crd_in_vb?: string | null;
  swed?: string | null;
  ship_window_end_date?: string | null;
  actual_ship_date?: string | null;
  unit_price_usd?: number | string | null;
  extra_cost_usd?: number | string | null;
  vendor_booking_no?: string | null;
  vendor_booking_pts?: string | null;
  old_swed?: string | null;
  shipment_status?: string | null;
  [key: string]: unknown;
}

export interface GeneratedLoadPlanRow {
  kind: 'data' | 'total';
  equip_type: string;
  po_number: string;
  factory_po_number: string;
  buyer_item_number: string;
  color_description: string;
  destination_country: string;
  warehouse_code: string;
  shipment_method: string;
  style_description: string;
  gender: string;
  order_type: string;
  quantity_prs: number;
  ctns: number;
  nw_kgs: number;
  gw_kgs: number;
  cbm: number;
  rtd: string;
  swed: string;
  swed_month: string;
  deadline_booking: string;
  vb_status_warning: string;
  unit_price_usd: number;
  extra_cost_usd: number;
  total_fob_amount: number;
  nexus_invoice_amount: number;
  vendor_booking_no: string;
  document_folder_no: string;
  nexus_invoice_status: string;
  nexus_docs_upload: string;
  factory_remark: string;
  is_check: boolean;
  invoice_number?: string;
  invoice_date: string;
  hts_code: string;
  po_category: string;
  season: string;
  vendor_name: string;
  buyer_name: string;
  final_destination_nxs: string;
  is_manual_split_warning: boolean;
}

export interface LoadPlanGenerationResult {
  rows: GeneratedLoadPlanRow[];
  duplicatePOs: string[];
  groupsProcessed: number;
  containerCount: number;
  checkCount: number;
  manualSplitCount: number;
}

const MAX_BLOCK_CBM = 64;
const AIR_BLOCK_CBM = 20;
const DIST_20DC_MAX_CBM = 25;

const toNum = (val: unknown): number => {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const n = Number(String(val ?? '').replace(/,/g, '').trim());
  return Number.isFinite(n) ? n : 0;
};

const normPO = (val: unknown): string =>
  String(val ?? '')
    .replace(/\u00A0/g, ' ')
    .trim()
    .toUpperCase();

const parseDateSafe = (val: unknown): Date | null => {
  if (!val) return null;
  if (val instanceof Date && !Number.isNaN(val.getTime())) return val;
  const s = String(val).trim();
  if (!s) return null;
  const d = new Date(s);
  return Number.isNaN(d.getTime()) ? null : d;
};

const formatDateShort = (d: Date | null): string => {
  if (!d) return '';
  const dd = String(d.getDate()).padStart(2, '0');
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  return `${dd}-${months[d.getMonth()]}-${d.getFullYear()}`;
};

const formatMonth = (d: Date | null): string => {
  if (!d) return '';
  return `${String(d.getMonth() + 1).padStart(2, '0')}.${d.getFullYear()}`;
};

const computeVBWarning = (deadline: Date | null, bookingNo: string): string => {
  if (!deadline) return '';
  if (bookingNo.trim()) return 'BOOKED';
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const dl = new Date(deadline);
  dl.setHours(0, 0, 0, 0);
  const diffDays = Math.round((dl.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));
  if (diffDays < 0) return 'OVERDUE';
  if (diffDays <= 2) return 'URGENT';
  if (diffDays <= 5) return 'WARNING';
  return 'ON TRACK';
};

function selectClosestPOsAtOrBelow(
  keys: string[],
  poTotals: Map<string, number>,
  capacityCBM: number
): string[] {
  const SCALE = 1000;
  const maxUnits = Math.floor(capacityCBM * SCALE + 0.5);
  if (keys.length === 0 || maxUnits <= 0) return [];

  const reachable = new Uint8Array(maxUnits + 1);
  const pickedIndex = new Int32Array(maxUnits + 1);
  const previousSum = new Int32Array(maxUnits + 1);
  reachable[0] = 1;

  for (let i = 0; i < keys.length; i++) {
    const itemUnits = Math.floor((poTotals.get(keys[i]) ?? 0) * SCALE + 0.5);
    if (itemUnits > 0 && itemUnits <= maxUnits) {
      for (let total = maxUnits; total >= itemUnits; total--) {
        if (!reachable[total] && reachable[total - itemUnits]) {
          reachable[total] = 1;
          pickedIndex[total] = i;
          previousSum[total] = total - itemUnits;
        }
      }
    }
  }

  let bestUnits = 0;
  for (let total = maxUnits; total >= 1; total--) {
    if (reachable[total]) {
      bestUnits = total;
      break;
    }
  }

  const chosen = new Set<string>();
  while (bestUnits > 0) {
    const idx = pickedIndex[bestUnits];
    chosen.add(keys[idx]);
    bestUnits = previousSum[bestUnits];
  }

  return keys.filter((k) => chosen.has(k));
}

function buildOptimizedCapacityBlocks(
  sourceKeys: string[],
  poTotals: Map<string, number>,
  capacityCBM: number
): Array<{ poKeys: string[]; cbm: number; reviewText?: string }> {
  const remaining = [...sourceKeys];
  const blocks: Array<{ poKeys: string[]; cbm: number; reviewText?: string }> = [];

  while (remaining.length > 0) {
    const remCBM = remaining.reduce((acc, k) => acc + (poTotals.get(k) ?? 0), 0);
    let selected: string[];
    if (remCBM <= capacityCBM + 1e-7) {
      selected = [...remaining];
    } else {
      selected = selectClosestPOsAtOrBelow(remaining, poTotals, capacityCBM);
      if (selected.length === 0) selected = [remaining[0]];
    }

    const blockCBM = selected.reduce((acc, k) => acc + (poTotals.get(k) ?? 0), 0);
    blocks.push({ poKeys: selected, cbm: blockCBM });

    const selSet = new Set(selected);
    for (let i = remaining.length - 1; i >= 0; i--) {
      if (selSet.has(remaining[i])) remaining.splice(i, 1);
    }
  }

  return blocks;
}

function getCapacityBlockPriority(cbm: number, orderType: string, isTruck: boolean): number {
  if (orderType === 'ON') {
    if (cbm >= 55) return 1;
    if (cbm > 45) return 2;
    if (cbm <= 2 && !isTruck) return 5;
    return 4;
  }
  if (orderType === 'DIST') {
    if (cbm >= 55) return 1;
    if (cbm >= 40) return 2;
    if (cbm >= 15) return 3;
    return 4;
  }
  return 99;
}

function buildManualSplitText(poList: string, totalCBM: number, isAir: boolean): string {
  const cap = isAir ? AIR_BLOCK_CBM : MAX_BLOCK_CBM;
  const label = isAir ? 'AIR' : '40HC';
  const count = Math.max(1, Math.floor((totalCBM + 1e-7) / cap));
  const fullCBM = count * cap;
  const rem = Math.abs(totalCBM - fullCBM) < 1e-7 ? 0 : totalCBM - fullCBM;
  let plan = `${count} x ${label} = ${fullCBM.toFixed(3)} CBM`;
  if (rem > 1e-7) {
    plan += ` + remaining ${rem.toFixed(3)} CBM for re-planning`;
  }
  return `Manual split suggestion: ${poList} = ${totalCBM.toFixed(3)} CBM. Suggested plan: ${plan}. Please split volume from Factory PO(s) manually.`;
}

function mapToDetailRow(r: SourceOrderRow, equipType: string, isCheck: boolean): GeneratedLoadPlanRow {
  const swedDate = parseDateSafe(r.swed ?? r.ship_window_end_date);
  const rtdDate = parseDateSafe(r.rtd ?? r.cargo_ready_date ?? r.est_crd_in_vb);
  const deadline = swedDate ? new Date(swedDate.getTime() - 14 * 24 * 60 * 60 * 1000) : null;
  const qty = toNum(r.quantity_prs);
  const unitPrice = toNum(r.unit_price_usd);
  const extraCost = toNum(r.extra_cost_usd);
  const totalFOB = qty * unitPrice;
  const nexusInv = totalFOB + extraCost;
  const bookingNo = String(r.vendor_booking_no ?? r.vendor_booking_pts ?? '').trim();

  return {
    kind: 'data',
    equip_type: equipType,
    po_number: String(r.po_number ?? r.po_number ?? '').trim(),
    factory_po_number: String(r.factory_po_number ?? '').trim(),
    buyer_item_number: String(r.buyer_item_number ?? '').trim(),
    color_description: String(r.color_description ?? '').trim(),
    destination_country: String(r.destination_country ?? '').trim(),
    warehouse_code: String(r.warehouse_code ?? '').trim(),
    shipment_method: String(r.shipment_method ?? '').trim(),
    style_description: String(r.style_description ?? '').trim(),
    gender: String(r.gender ?? '').trim(),
    order_type: String(r.order_type ?? r.po_category ?? '').trim(),
    quantity_prs: qty,
    ctns: toNum(r.ctns),
    nw_kgs: toNum(r.nw_kgs),
    gw_kgs: toNum(r.gw_kgs),
    cbm: toNum(r.cbm),
    rtd: formatDateShort(rtdDate),
    swed: formatDateShort(swedDate),
    swed_month: formatMonth(swedDate),
    deadline_booking: formatDateShort(deadline),
    vb_status_warning: computeVBWarning(deadline, bookingNo),
    unit_price_usd: unitPrice,
    extra_cost_usd: extraCost,
    total_fob_amount: totalFOB,
    nexus_invoice_amount: nexusInv,
    vendor_booking_no: bookingNo,
    document_folder_no: '',
    nexus_invoice_status: 'Not yet',
    nexus_docs_upload: 'Not yet',
    factory_remark: '',
    is_check: isCheck,
    invoice_date: formatDateShort(parseDateSafe(r.invoice_date)),
    hts_code: String(r.hts_code ?? '').trim(),
    po_category: String(r.po_category ?? '').trim(),
    season: String(r.season ?? '').trim(),
    vendor_name: String(r.vendor_name ?? 'WSV').trim(),
    buyer_name: String(r.buyer_name ?? '').trim(),
    final_destination_nxs: String(r.final_destination_nxs ?? '').trim(),
    is_manual_split_warning: false,
  };
}

function makeTotalRow(
  items: GeneratedLoadPlanRow[],
  equipType: string,
  warningText = ''
): GeneratedLoadPlanRow {
  return {
    kind: 'total',
    equip_type: `Total ${equipType}`,
    po_number: '',
    factory_po_number: '',
    buyer_item_number: '',
    color_description: '',
    destination_country: '',
    warehouse_code: '',
    shipment_method: '',
    style_description: '',
    gender: '',
    order_type: '',
    quantity_prs: items.reduce((s, r) => s + r.quantity_prs, 0),
    ctns: items.reduce((s, r) => s + r.ctns, 0),
    nw_kgs: items.reduce((s, r) => s + r.nw_kgs, 0),
    gw_kgs: items.reduce((s, r) => s + r.gw_kgs, 0),
    cbm: items.reduce((s, r) => s + r.cbm, 0),
    rtd: '',
    swed: '',
    swed_month: '',
    deadline_booking: '',
    vb_status_warning: '',
    unit_price_usd: 0,
    extra_cost_usd: items.reduce((s, r) => s + r.extra_cost_usd, 0),
    total_fob_amount: items.reduce((s, r) => s + r.total_fob_amount, 0),
    nexus_invoice_amount: items.reduce((s, r) => s + r.nexus_invoice_amount, 0),
    vendor_booking_no: '',
    document_folder_no: '',
    nexus_invoice_status: '',
    nexus_docs_upload: '',
    factory_remark: warningText,
    is_check: equipType === 'CHECK',
    invoice_date: '',
    hts_code: '',
    po_category: '',
    season: '',
    vendor_name: '',
    buyer_name: '',
    final_destination_nxs: '',
    is_manual_split_warning: Boolean(warningText),
  };
}

export function generateLoadPlanFromOrders(
  sourceRows: SourceOrderRow[],
  existingFactoryPOs: string[] = []
): LoadPlanGenerationResult {
  const existingSet = new Set(existingFactoryPOs.map(normPO).filter(Boolean));
  const duplicateSet = new Set<string>();

  for (const r of sourceRows) {
    const pk = normPO(r.factory_po_number);
    if (pk && existingSet.has(pk)) duplicateSet.add(String(r.factory_po_number ?? '').trim());
  }

  // Group by SWED | Warehouse | Country | Shipment Method | Order Type
  const groups = new Map<string, SourceOrderRow[]>();
  for (const r of sourceRows) {
    const swed = String(r.swed ?? r.ship_window_end_date ?? '').trim();
    const wh = String(r.warehouse_code ?? '').trim();
    const country = String(r.destination_country ?? '').trim();
    const ship = String(r.shipment_method ?? '').trim();
    const orderType = String(r.order_type ?? r.po_category ?? '').trim();
    const key = `${swed}|${wh}|${country}|${ship}|${orderType}`.toUpperCase();
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key)!.push(r);
  }

  const outRows: GeneratedLoadPlanRow[] = [];
  let containerCount = 0;
  let checkCount = 0;
  let manualSplitCount = 0;

  for (const [, gRows] of groups) {
    gRows.sort((a, b) => {
      const k1 = `${a.factory_po_number ?? ''}|${a.buyer_item_number ?? ''}`;
      const k2 = `${b.factory_po_number ?? ''}|${b.buyer_item_number ?? ''}`;
      return k1.localeCompare(k2);
    });

    const poRows = new Map<string, SourceOrderRow[]>();
    const poTotals = new Map<string, number>();
    const poOrder: string[] = [];

    gRows.forEach((r, idx) => {
      const poKey = String(r.factory_po_number ?? '').trim() || `__BLANK_PO_${idx}`;
      if (!poRows.has(poKey)) {
        poRows.set(poKey, []);
        poTotals.set(poKey, 0);
        poOrder.push(poKey);
      }
      poRows.get(poKey)!.push(r);
      const cbm = Math.max(0, toNum(r.cbm));
      poTotals.set(poKey, (poTotals.get(poKey) ?? 0) + cbm);
    });

    const shipMethod = String(gRows[0]?.shipment_method ?? '').toUpperCase();
    const orderType = String(gRows[0]?.order_type ?? gRows[0]?.po_category ?? '').toUpperCase();
    const isAir = shipMethod.includes('AIR');
    const isTruck = shipMethod.includes('TRUCK');
    let fclCounter = 0;

    const nextFcl = (type: string) => {
      fclCounter += 1;
      return `FCL(${type})_${String(fclCounter).padStart(2, '0')}`;
    };

    const emitBlock = (keys: string[], equipType: string, isCheck = false, warning = '') => {
      const items: GeneratedLoadPlanRow[] = [];
      for (const k of keys) {
        const list = poRows.get(k) ?? [];
        for (const row of list) items.push(mapToDetailRow(row, equipType, isCheck));
      }
      if (items.length === 0) return;
      outRows.push(...items);
      outRows.push(makeTotalRow(items, equipType, warning));
      containerCount += 1;
    };

    if (isAir) {
      const totalCBM = poOrder.reduce((s, k) => s + (poTotals.get(k) ?? 0), 0);
      if (totalCBM <= 2) {
        emitBlock(poOrder, 'PRIVATE PARCEL');
        continue;
      }

      const validKeys: string[] = [];
      for (const k of poOrder) {
        const cbm = poTotals.get(k) ?? 0;
        if (cbm > AIR_BLOCK_CBM) {
          emitBlock([k], 'CHECK', true, buildManualSplitText(k, cbm, true));
          checkCount += 1;
        } else {
          validKeys.push(k);
        }
      }

      const sorted = [...validKeys].sort((a, b) => (poTotals.get(b) ?? 0) - (poTotals.get(a) ?? 0));
      const airBlocks: Array<{ keys: string[]; total: number }> = [];

      for (const k of sorted) {
        const cbm = poTotals.get(k) ?? 0;
        let bestIdx = -1;
        let bestRem = AIR_BLOCK_CBM + 1;
        for (let i = 0; i < airBlocks.length; i++) {
          if (airBlocks[i].total + cbm <= AIR_BLOCK_CBM) {
            const rem = AIR_BLOCK_CBM - (airBlocks[i].total + cbm);
            if (rem < bestRem) {
              bestRem = rem;
              bestIdx = i;
            }
          }
        }
        if (bestIdx === -1) airBlocks.push({ keys: [k], total: cbm });
        else {
          airBlocks[bestIdx].keys.push(k);
          airBlocks[bestIdx].total += cbm;
        }
      }

      for (const b of airBlocks) emitBlock(b.keys, 'AIR');
    } else {
      const validKeys: string[] = [];
      for (const k of poOrder) {
        const cbm = poTotals.get(k) ?? 0;
        if (cbm > MAX_BLOCK_CBM) {
          emitBlock([k], 'CHECK', true, buildManualSplitText(k, cbm, false));
          checkCount += 1;
        } else {
          validKeys.push(k);
        }
      }

      if (validKeys.length === 0) continue;

      const planned = buildOptimizedCapacityBlocks(validKeys, poTotals, MAX_BLOCK_CBM);

      // Mark manual split suggestions across LCL blocks > 64 CBM
      const lclBlocks = planned.filter(
        (b) => getCapacityBlockPriority(b.cbm, orderType, isTruck) === 4
      );
      if (lclBlocks.length >= 2) {
        const lclSum = lclBlocks.reduce((s, b) => s + b.cbm, 0);
        if (lclSum > MAX_BLOCK_CBM + 1e-7) {
          const allPOs = lclBlocks.map((b) => b.poKeys.join(' + ')).join(' + ');
          const warning = buildManualSplitText(allPOs, lclSum, false);
          lclBlocks.forEach((b) => {
            b.reviewText = warning;
          });
          manualSplitCount += 1;
        }
      }

      // Sort by equipment priority descending before FCL numbering
      const ordered = [...planned].sort(
        (a, b) =>
          getCapacityBlockPriority(a.cbm, orderType, isTruck) -
          getCapacityBlockPriority(b.cbm, orderType, isTruck)
      );

      for (const b of ordered) {
        if (orderType === 'ON') {
          let eq = 'LCL';
          if (b.cbm <= 2 && !isTruck) eq = 'PRIVATE PARCEL';
          else if (b.cbm <= 45) eq = 'LCL';
          else if (b.cbm < 55) eq = nextFcl("40'DC");
          else eq = nextFcl("40'HC");
          emitBlock(b.poKeys, eq, false, b.reviewText ?? '');
        } else if (orderType === 'DIST') {
          if (b.cbm < 15) {
            emitBlock(b.poKeys, 'LCL', false, b.reviewText ?? '');
          } else if (b.cbm <= 25) {
            emitBlock(b.poKeys, nextFcl("20'DC"));
          } else if (b.cbm < 40) {
            const eligible: string[] = [];
            let remCBM = 0;
            for (const k of b.poKeys) {
              const cbm = poTotals.get(k) ?? 0;
              if (cbm > DIST_20DC_MAX_CBM) {
                emitBlock([k], 'CHECK', true, `PO > ${DIST_20DC_MAX_CBM} CBM cannot fit intact into 20'DC.`);
                checkCount += 1;
              } else {
                eligible.push(k);
                remCBM += cbm;
              }
            }
            if (eligible.length > 0) {
              if (remCBM <= 25) {
                emitBlock(eligible, remCBM < 15 ? 'LCL' : nextFcl("20'DC"));
              } else {
                const fclKeys = selectClosestPOsAtOrBelow(eligible, poTotals, DIST_20DC_MAX_CBM);
                const fclSet = new Set(fclKeys);
                const lclKeys = eligible.filter((k) => !fclSet.has(k));
                if (fclKeys.length > 0) emitBlock(fclKeys, nextFcl("20'DC"));
                if (lclKeys.length > 0) emitBlock(lclKeys, 'LCL');
              }
            }
          } else if (b.cbm < 55) {
            emitBlock(b.poKeys, nextFcl("40'DC"));
          } else {
            emitBlock(b.poKeys, nextFcl("40'HC"));
          }
        } else {
          emitBlock(b.poKeys, 'CHECK', true, 'Unknown Order Type — review manually.');
          checkCount += 1;
        }
      }
    }
  }

  // Group outRows into blocks (data rows + their trailing total row) and sort:
  // 1) SWED ascending (earlier date on top)
  // 2) Block CBM ascending (smallest CBM on top per date)
  // 3) Method priority: Air -> LCL -> FCL
  const parseSwedToMs = (val: unknown): number => {
    const s = String(val ?? '').trim();
    if (!s) return Number.MAX_SAFE_INTEGER;
    const iso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
    if (iso) return Date.UTC(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
    const dmy = s.match(/^(\d{1,2})[-/]([A-Za-z]{3}|\d{1,2})[-/](\d{4})$/);
    if (dmy) {
      const months: Record<string, number> = {
        jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
        jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11,
      };
      const mStr = dmy[2].toLowerCase();
      const mIdx = mStr in months ? months[mStr] : Number(mStr) - 1;
      if (mIdx >= 0 && mIdx <= 11) {
        return Date.UTC(Number(dmy[3]), mIdx, Number(dmy[1]));
      }
    }
    const parsed = Date.parse(s);
    return Number.isNaN(parsed) ? Number.MAX_SAFE_INTEGER : parsed;
  };

  const getBlockMethodRank = (blockRows: GeneratedLoadPlanRow[]): number => {
    const dataRows = blockRows.filter((r) => r.kind !== 'total');
    const sample = dataRows[0] ?? blockRows[0];
    const method = String(sample?.shipment_method ?? '').trim().toUpperCase();
    const equip = String(sample?.equip_type ?? '').trim().toUpperCase();
    if (method.includes('AIR') || equip.includes('AIR') || equip.includes('PRIVATE PARCEL')) return 0;
    if (method.includes('LCL') || equip.includes('LCL')) return 1;
    if (method.includes('FCL') || equip.includes('FCL')) return 2;
    return 3;
  };

  const blocks: GeneratedLoadPlanRow[][] = [];
  let curBlock: GeneratedLoadPlanRow[] = [];
  for (const r of outRows) {
    curBlock.push(r);
    if (r.kind === 'total') {
      blocks.push(curBlock);
      curBlock = [];
    }
  }
  if (curBlock.length > 0) blocks.push(curBlock);

  blocks.sort((a, b) => {
    const aData = a.filter((r) => r.kind !== 'total');
    const bData = b.filter((r) => r.kind !== 'total');

    const aSwed = aData.length > 0 ? Math.min(...aData.map((r) => parseSwedToMs(r.swed))) : Number.MAX_SAFE_INTEGER;
    const bSwed = bData.length > 0 ? Math.min(...bData.map((r) => parseSwedToMs(r.swed))) : Number.MAX_SAFE_INTEGER;
    if (aSwed !== bSwed) return aSwed - bSwed;

    const aTotal = a.find((r) => r.kind === 'total');
    const bTotal = b.find((r) => r.kind === 'total');
    const aCbm = Number(aTotal?.cbm ?? aData.reduce((s, r) => s + (Number(r.cbm) || 0), 0));
    const bCbm = Number(bTotal?.cbm ?? bData.reduce((s, r) => s + (Number(r.cbm) || 0), 0));
    if (aCbm !== bCbm) return aCbm - bCbm;

    return getBlockMethodRank(a) - getBlockMethodRank(b);
  });

  const sortedOutRows = blocks.flat();

  return {
    rows: sortedOutRows,
    duplicatePOs: Array.from(duplicateSet),
    groupsProcessed: groups.size,
    containerCount,
    checkCount,
    manualSplitCount,
  };
}
export async function exportGeneratedLoadPlanExcel(
  rows: GeneratedLoadPlanRow[],
  fileName?: string
): Promise<void> {
  const HEADERS = [
    'SWED month', 'Invoice number', 'Invoice date', 'Nexus Invoice status',
    'Packing Plan Number (PP#)', 'SSCC scanning', 'Deadline booking', 'VB status warning',
    'Vendor Booking No. (PTS#)', 'PTS status', 'PTS Created date', 'Nexus booking (TP#)',
    'Forwarder name (LSP)', 'Forwarder booking#', 'FWD booking received date', 'Forwarder B/L#',
    "Cut off time (LSP's booking)", 'Shipment status', 'Nexus packing list no.', 'Nexus docs upload',
    'FTY remark', 'PO Number', 'Factory PO Number', 'Buyer Item Number',
    'Color Description', 'Destination Country', 'Warehouse Code', 'Style Description',
    'Gender', 'Order Type', 'Shipment method', 'Equip type',
    'FTY Equipment remark', 'New SWED (Exgo)', 'Late VB Reason', 'Quantity (prs)',
    'CTNS', 'N.W (kgs)', 'G.W (kgs)', 'CBM',
    'Requested ready date (RTD)', 'Ship Window End Date', 'Est Cargo Ready date in VB', 'Actual Ship Date',
    'Unit price (usd)', 'Total FOB amount', 'Extra cost (usd)', 'Nexus invoice amount (usd)',
    'HTS Code', 'PO Category', 'Season', 'Vendor name',
    'Buyer Name', 'Final Destination_Nxs', 'Vessel or Flight no.', 'Vessel or Flight ETD',
    'Vessel or Flight ATD (Departed)', 'Container No.', 'Seal No.', 'Place of Delivery',
    'Final Destination', 'SI/VGM cut-off date/time ', 'Place of CFS/CY drop off', 'CFS/CY Cut-off date/time',
    'Exit Factory date/time', 'FI/DI schedule', 'Actual FI  Date', 'Inspection Status',
    'No. of Micro pak (strip)'
  ];

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Final Load Plan');

  // Header row (giống style modCreateLoadPlan)
  const headerRow = ws.addRow(HEADERS);
  headerRow.height = 30;
  headerRow.eachCell((cell) => {
    cell.font = { name: 'Times New Roman', size: 11, bold: true, color: { argb: 'FF000000' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F4F7' } };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFD0D5DD' } },
      bottom: { style: 'thin', color: { argb: 'FFD0D5DD' } },
      left: { style: 'thin', color: { argb: 'FFD0D5DD' } },
      right: { style: 'thin', color: { argb: 'FFD0D5DD' } },
    };
  });

  // Data & Total rows
  for (const r of rows) {
    const isTotal = r.kind === 'total';
    const rowValues: (string | number)[] = [
      isTotal ? '' : r.swed_month,
      (isTotal ? '' : (r.invoice_number ?? '')),
      isTotal ? '' : r.invoice_date,
      isTotal ? '' : r.nexus_invoice_status,
      '',
      isTotal ? '' : r.document_folder_no,
      isTotal ? '' : r.deadline_booking,
      isTotal ? '' : r.vb_status_warning,
      isTotal ? '' : r.vendor_booking_no,
      '', '', '', '', '', '', '', '', '', '',
      isTotal ? '' : r.nexus_docs_upload,
      r.factory_remark,
      isTotal ? '' : r.po_number,
      isTotal ? '' : r.factory_po_number,
      isTotal ? '' : r.buyer_item_number,
      isTotal ? '' : r.color_description,
      isTotal ? '' : r.destination_country,
      isTotal ? '' : r.warehouse_code,
      isTotal ? '' : r.style_description,
      isTotal ? '' : r.gender,
      isTotal ? '' : r.order_type,
      isTotal ? '' : r.shipment_method,
      r.equip_type,
      '', '', '',
      r.quantity_prs,
      r.ctns,
      r.nw_kgs,
      r.gw_kgs,
      r.cbm,
      isTotal ? '' : r.rtd,
      isTotal ? '' : r.swed,
      '', '',
      isTotal ? '' : r.unit_price_usd,
      r.total_fob_amount,
      isTotal ? '' : r.extra_cost_usd,
      r.nexus_invoice_amount,
      isTotal ? '' : r.hts_code,
      isTotal ? '' : r.po_category,
      isTotal ? '' : r.season,
      isTotal ? '' : r.vendor_name,
      isTotal ? '' : r.buyer_name,
      isTotal ? '' : r.final_destination_nxs,
      '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''
    ];

    const excelRow = ws.addRow(rowValues);
    excelRow.height = 16.5;

    excelRow.eachCell({ includeEmpty: true }, (cell, colNum) => {
      // Base font
      if (isTotal) {
        const fontColor = r.is_manual_split_warning ? 'FF9C5700' : 'FF000000';
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFDAE9F8' }, // RGB(218, 233, 248) như VBA
        };
        cell.font = {
          name: 'Times New Roman',
          size: 11,
          italic: true,
          bold: false,
          color: { argb: fontColor },
        };
      } else if (r.is_check) {
        cell.font = {
          name: 'Times New Roman',
          size: 11,
          bold: colNum === 32, // Equip type
          color: { argb: 'FFFF0000' },
        };
      } else {
        cell.font = {
          name: 'Times New Roman',
          size: 11,
          color: { argb: 'FF000000' },
        };
      }
      cell.alignment = { vertical: 'middle' };

      // Number formats giống modCreateLoadPlan
      if (colNum === 36 || colNum === 37) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 38 || colNum === 39) {
        cell.numFmt = '#,##0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 40) {
        cell.numFmt = '#,##0.000';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 45 || colNum === 47) {
        if (!isTotal) cell.numFmt = '$#,##0.0000';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 46 || colNum === 48) {
        cell.numFmt = '$#,##0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 32) {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      } else if (colNum === 21 && isTotal && r.factory_remark) {
        cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: false };
      }

      // Light border
      cell.border = {
        top: { style: 'thin', color: { argb: isTotal ? 'FFB8CBE0' : 'FFE5E7EB' } },
        bottom: { style: 'thin', color: { argb: isTotal ? 'FFB8CBE0' : 'FFE5E7EB' } },
        left: { style: 'thin', color: { argb: 'FFE5E7EB' } },
        right: { style: 'thin', color: { argb: 'FFE5E7EB' } },
      };
    });
  }

  // Auto-fit column widths (Header + dữ liệu, kèm đệm an toàn)
  HEADERS.forEach((header, idx) => {
    const colNum = idx + 1;
    let maxLen = header.replace(/\n/g, ' ').length;

    ws.eachRow({ includeEmpty: false }, (row, rowNum) => {
      if (rowNum === 1) return;
      const val = row.getCell(colNum).value;
      if (val === null || val === undefined) return;
      const str = String(val);
      // Với các cột ngày/số/chữ thường lấy độ dài thực
      if (str.length > maxLen) {
        maxLen = str.length;
      }
    });

    // Riêng cột FTY remark (21) giới hạn rộng hơn chút nếu có cảnh báo dài
    if (colNum === 21) {
      ws.getColumn(colNum).width = Math.min(Math.max(maxLen + 3, 18), 48);
    } else {
      ws.getColumn(colNum).width = Math.min(Math.max(maxLen + 3, 12), 40);
    }
  });

  // Freeze header row
  ws.views = [{ state: 'frozen', ySplit: 1 }];

  // Download file in browser
  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const todayStr = new Date().toISOString().slice(0, 10);
  a.href = url;
  a.download = fileName || `Final_Load_Plan_${todayStr}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}