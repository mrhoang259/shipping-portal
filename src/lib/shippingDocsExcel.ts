import ExcelJS from 'exceljs';

export interface ShippingDocInvoiceItem {
  po_number: string;
  wsv_po_number: string;
  buyer_item_number: string;
  style_description: string;
  color_description: string;
  hts_code: string;
  quantity: number;
  unit_price: number;
  gender?: string;
}

export interface ShippingDocPackingRow {
  first_carton: number | string;
  last_carton: number | string;
  size: string | number;
  no_of_carton: number;
  quantity_pair: number;
  nw_kgs: number;
  total_nw_kgs: number;
  gw_kgs: number;
  total_gw_kgs: number;
  volume_cbm: number;
  length_cm?: number | string;
  width_cm?: number | string;
  height_cm?: number | string;
}

export interface ShippingDocPackingBlock {
  po_number: string;
  wsv_po_number?: string;
  buyer_item_number: string;
  style_description: string;
  color_description: string;
  gender: string;
  rows: ShippingDocPackingRow[];
}

export interface ShippingDocRecord {
  id?: string;
  invoice_no: string;
  invoice_date: string;
  warehouse_code: string;
  shipment_method: string;
  vessel_flight_no?: string;
  vessel_flight_etd?: string;
  place_of_delivery?: string;
  consignee_text: string;
  ship_to_text: string;
  quantity_prs?: number;
  total_amount?: number;
  ctns?: number;
  nw_kgs?: number;
  gw_kgs?: number;
  cbm?: number;
  items_json: ShippingDocInvoiceItem[];
  packing_blocks_json: ShippingDocPackingBlock[];
}

export function normalizeShipmentMethod(method: string): string {
  const clean = (method || '').trim().replace(/\s*&\s*/g, ' & ');
  if (clean.toLowerCase() === 'ocean & air' || clean.toLowerCase() === 'ocean&air') {
    return 'Ocean & Air';
  }
  return clean;
}

export function numberToWordsUSD(amount: number): string {
  const ones = ['', 'ONE', 'TWO', 'THREE', 'FOUR', 'FIVE', 'SIX', 'SEVEN', 'EIGHT', 'NINE'];
  const teens = ['TEN', 'ELEVEN', 'TWELVE', 'THIRTEEN', 'FOURTEEN', 'FIFTEEN', 'SIXTEEN', 'SEVENTEEN', 'EIGHTEEN', 'NINETEEN'];
  const tens = ['', '', 'TWENTY', 'THIRTY', 'FORTY', 'FIFTY', 'SIXTY', 'SEVENTY', 'EIGHTY', 'NINETY'];
  const thousands = ['', 'THOUSAND', 'MILLION', 'BILLION'];

  const convertChunk = (n: number): string => {
    let str = '';
    if (n >= 100) {
      str += ones[Math.floor(n / 100)] + ' HUNDRED ';
      n %= 100;
    }
    if (n >= 10 && n <= 19) {
      str += teens[n - 10] + ' ';
    } else if (n >= 20) {
      str += tens[Math.floor(n / 10)] + ' ';
      n %= 10;
    }
    if (n > 0) str += ones[n] + ' ';
    return str.trim();
  };

  const fixed = Math.abs(Number(amount) || 0).toFixed(2);
  const [intPartStr, decPartStr] = fixed.split('.');
  let intVal = parseInt(intPartStr, 10);
  const cents = parseInt(decPartStr, 10);
  if (intVal === 0 && cents === 0) return 'ZERO DOLLARS ONLY.';

  let words = '';
  let i = 0;
  while (intVal > 0) {
    const chunk = intVal % 1000;
    if (chunk > 0) {
      words = convertChunk(chunk) + (thousands[i] ? ' ' + thousands[i] : '') + (words ? ' ' + words : '');
    }
    intVal = Math.floor(intVal / 1000);
    i++;
  }
  const dollarText = words ? `${words} DOLLARS` : 'ZERO DOLLARS';
  return cents > 0 ? `${dollarText} AND ${convertChunk(cents)} CENTS ONLY.` : `${dollarText} ONLY.`;
}

function copyRowStyle(ws: ExcelJS.Worksheet, fromRow: number, toRow: number, maxCol: number) {
  const src = ws.getRow(fromRow);
  const dst = ws.getRow(toRow);
  dst.height = src.height;
  for (let c = 1; c <= maxCol; c++) {
    const sCell = src.getCell(c);
    const dCell = dst.getCell(c);
    dCell.style = JSON.parse(JSON.stringify(sCell.style || {}));
  }
}

function copyRowContentAndStyle(ws: ExcelJS.Worksheet, fromRow: number, toRow: number, maxCol: number) {
  const src = ws.getRow(fromRow);
  const dst = ws.getRow(toRow);
  dst.height = src.height;
  for (let c = 1; c <= maxCol; c++) {
    const sCell = src.getCell(c);
    const dCell = dst.getCell(c);
    dCell.value = sCell.value;
    dCell.style = JSON.parse(JSON.stringify(sCell.style || {}));
  }
}

function applyFitAllColumnsOnePage(ws: ExcelJS.Worksheet) {
  ws.pageSetup.paperSize = 9; // A4
  ws.pageSetup.fitToPage = true;
  ws.pageSetup.fitToWidth = 1;
  ws.pageSetup.fitToHeight = 0;
}

function cleanDimensionValue(val: unknown): number | string {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val === 'number') {
    if (!Number.isFinite(val) || val <= 0) return '';
    return Number(val.toFixed(1));
  }
  const str = String(val).trim();
  if (!str) return '';
  const num = Number(str.replace(/,/g, ''));
  if (!Number.isNaN(num) && Number.isFinite(num)) {
    if (num <= 0) return '';
    return Number(num.toFixed(1));
  }
  return str;
}

export async function generateShippingDocWorkbook(doc: ShippingDocRecord): Promise<ExcelJS.Buffer> {
  const res = await fetch('/templates/inv-pkl-template.xlsx');
  if (!res.ok) {
    throw new Error('Không tìm thấy file template tại /templates/inv-pkl-template.xlsx');
  }
  const tplBuffer = await res.arrayBuffer();

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(tplBuffer);

  const items = doc.items_json || [];
  const totalQty = items.reduce((s, x) => s + Number(x.quantity || 0), 0);
  const totalAmt = items.reduce((s, x) => s + Number(x.quantity || 0) * Number(x.unit_price || 0), 0);
  const totalCtns = Number(doc.ctns || 0);
  const totalNW = Number(doc.nw_kgs || 0);
  const totalGW = Number(doc.gw_kgs || 0);
  const totalCBM = Number(doc.cbm || 0);

  // ==================== SHEET 1: INVOICE ====================
  const wsInv = wb.getWorksheet('Invoice') || wb.worksheets[0];
  if (wsInv) {
    applyFitAllColumnsOnePage(wsInv);

    wsInv.getCell('F4').value = doc.invoice_no;
    wsInv.getCell('F5').value = doc.invoice_date ? new Date(doc.invoice_date) : '';
    wsInv.getCell('D8').value = doc.warehouse_code || '';
    wsInv.getCell('A9').value = doc.consignee_text || '';
    wsInv.getCell('A18').value = doc.ship_to_text || '';
    wsInv.getCell('F18').value = doc.shipment_method || '';
    wsInv.getCell('F19').value = doc.vessel_flight_no || '';
    wsInv.getCell('F20').value = doc.vessel_flight_etd ? new Date(doc.vessel_flight_etd) : '';
    wsInv.getCell('F22').value = doc.place_of_delivery || '';

    const startRow = 33;
    const extraRows = Math.max(0, items.length - 1);
    if (extraRows > 0) {
      wsInv.spliceRows(startRow + 1, 0, ...Array.from({ length: extraRows }, () => []));
      for (let i = 1; i <= extraRows; i++) {
        copyRowStyle(wsInv, startRow, startRow + i, 9);
      }
    }

    items.forEach((it, idx) => {
      const r = startRow + idx;
      const qty = Number(it.quantity || 0);
      const price = Number(it.unit_price || 0);
      wsInv.getCell(r, 1).value = it.po_number || '';
      wsInv.getCell(r, 2).value = it.wsv_po_number || '';
      wsInv.getCell(r, 3).value = it.buyer_item_number || '';
      wsInv.getCell(r, 4).value = it.style_description || '';
      wsInv.getCell(r, 5).value = it.color_description || '';
      wsInv.getCell(r, 6).value = it.hts_code || '';
      wsInv.getCell(r, 7).value = qty;
      wsInv.getCell(r, 8).value = price;
      wsInv.getCell(r, 9).value = qty * price;
    });

    const totalRow = startRow + Math.max(1, items.length);
    wsInv.getCell(totalRow, 7).value = totalQty;
    wsInv.getCell(totalRow, 9).value = totalAmt;
    wsInv.getCell(totalRow + 2, 9).value = totalAmt;
    wsInv.getCell(totalRow + 3, 2).value = numberToWordsUSD(totalAmt);
    wsInv.getCell(totalRow + 5, 2).value = totalQty;
    wsInv.getCell(totalRow + 6, 2).value = totalCtns;
    wsInv.getCell(totalRow + 7, 2).value = Number(totalNW.toFixed(3));
    wsInv.getCell(totalRow + 8, 2).value = Number(totalGW.toFixed(3));
  }

  // ==================== SHEET 2: PACKING LIST ====================
  const wsPkl = wb.getWorksheet('Packing list') || wb.worksheets[1];
  if (wsPkl) {
    applyFitAllColumnsOnePage(wsPkl);
    wsPkl.pageSetup.printTitlesRow = '35:35';

    wsPkl.getCell('I4').value = doc.consignee_text || '';
    wsPkl.getCell('A12').value = doc.ship_to_text || '';
    wsPkl.getCell('M12').value = doc.shipment_method || '';
    wsPkl.getCell('M13').value = doc.vessel_flight_no || '';
    wsPkl.getCell('M14').value = doc.vessel_flight_etd ? new Date(doc.vessel_flight_etd) : '';
    wsPkl.getCell('M16').value = doc.place_of_delivery || '';

    wsPkl.getCell('D24').value = totalQty;
    wsPkl.getCell('D25').value = totalCtns;
    wsPkl.getCell('K24').value = Number(totalNW.toFixed(3));
    wsPkl.getCell('K25').value = Number(totalGW.toFixed(3));
    wsPkl.getCell('O24').value = Number(totalCBM.toFixed(4));

    const blocks = doc.packing_blocks_json || [];
    if (blocks.length > 0) {
      const META_START = 29;
      const DATA_START = 36;
      const MAX_COL = 17;

      let tplTotalRow = 50;
      for (let r = DATA_START; r <= wsPkl.rowCount; r++) {
        const val = String(wsPkl.getCell(r, 1).value ?? '').trim().toUpperCase();
        if (val === 'TOTAL') {
          tplTotalRow = r;
          break;
        }
      }
      const tplRowCount = Math.max(0, tplTotalRow - DATA_START);

      for (let r = DATA_START; r < tplTotalRow; r++) {
        for (let c = 1; c <= MAX_COL; c++) {
          wsPkl.getCell(r, c).value = null;
        }
      }

      const firstBlk = blocks[0];
      const firstRows = (firstBlk.rows || []).filter(
        (r) =>
          String(r.size ?? '').trim() !== '' ||
          Number(r.no_of_carton || 0) > 0 ||
          Number(r.quantity_pair || 0) > 0
      );

      wsPkl.getCell('D29').value = firstBlk.po_number || '';
      wsPkl.getCell('K29').value = firstBlk.wsv_po_number || '';
      wsPkl.getCell('D30').value = firstBlk.buyer_item_number || '';
      wsPkl.getCell('D31').value = firstBlk.style_description || '';
      wsPkl.getCell('D32').value = firstBlk.color_description || '';
      wsPkl.getCell('D33').value = firstBlk.gender || 'Unisex';

      let curTotalRow = tplTotalRow;
      if (firstRows.length > tplRowCount) {
        const addCount = firstRows.length - tplRowCount;
        wsPkl.spliceRows(tplTotalRow, 0, ...Array.from({ length: addCount }, () => []));
        for (let i = 0; i < addCount; i++) {
          copyRowStyle(wsPkl, DATA_START, tplTotalRow + i, MAX_COL);
        }
        curTotalRow = tplTotalRow + addCount;
      } else if (firstRows.length < tplRowCount) {
        const removeCount = tplRowCount - firstRows.length;
        wsPkl.spliceRows(DATA_START + firstRows.length, removeCount);
        curTotalRow = tplTotalRow - removeCount;
      }

      const writeBlockRowsAndTotal = (
        rowsData: ShippingDocPackingRow[],
        dataStartRow: number,
        totalRowIdx: number
      ) => {
        let sumCtns = 0;
        let sumPairs = 0;
        let sumNW = 0;
        let sumGW = 0;
        let sumVol = 0;

        rowsData.forEach((pr, idx) => {
          const r = dataStartRow + idx;
          sumCtns += Number(pr.no_of_carton || 0);
          sumPairs += Number(pr.quantity_pair || 0);
          sumNW += Number(pr.total_nw_kgs || 0);
          sumGW += Number(pr.total_gw_kgs || 0);
          sumVol += Number(pr.volume_cbm || 0);

          wsPkl.getCell(`A${r}`).value = pr.first_carton ?? '';
          wsPkl.getCell(`B${r}`).value = pr.last_carton ?? '';
          wsPkl.getCell(`D${r}`).value = pr.size ?? '';
          wsPkl.getCell(`E${r}`).value = Number(pr.no_of_carton || 0);
          wsPkl.getCell(`F${r}`).value = Number(pr.quantity_pair || 0);
          wsPkl.getCell(`H${r}`).value = Number(pr.nw_kgs || 0);
          wsPkl.getCell(`I${r}`).value = Number(pr.total_nw_kgs || 0);
          wsPkl.getCell(`K${r}`).value = Number(pr.gw_kgs || 0);
          wsPkl.getCell(`L${r}`).value = Number(pr.total_gw_kgs || 0);
          wsPkl.getCell(`N${r}`).value = Number(pr.volume_cbm || 0);
          wsPkl.getCell(`O${r}`).value = cleanDimensionValue(pr.length_cm);
          wsPkl.getCell(`P${r}`).value = cleanDimensionValue(pr.width_cm);
          wsPkl.getCell(`Q${r}`).value = cleanDimensionValue(pr.height_cm);
        });

        // Merge doc cac cot chung cho thung carton mix nhieu size
        const mergeCols = ['A', 'B', 'E', 'H', 'I', 'K', 'L', 'N', 'O', 'P', 'Q'];
        let gStart = 0;
        while (gStart < rowsData.length) {
          let gEnd = gStart;
          while (
            gEnd + 1 < rowsData.length &&
            String(rowsData[gEnd + 1].first_carton ?? '').trim() === '' &&
            String(rowsData[gEnd + 1].last_carton ?? '').trim() === '' &&
            Number(rowsData[gEnd + 1].no_of_carton || 0) === 0
          ) {
            gEnd++;
          }
          if (gEnd > gStart) {
            const rTop = dataStartRow + gStart;
            const rBot = dataStartRow + gEnd;
            mergeCols.forEach((col) => {
              wsPkl.mergeCells(`${col}${rTop}:${col}${rBot}`);
              const cell = wsPkl.getCell(`${col}${rTop}`);
              cell.alignment = {
                ...(cell.alignment || {}),
                horizontal: 'center',
                vertical: 'middle',
              };
            });
          }
          gStart = gEnd + 1;
        }

        wsPkl.getCell(`A${totalRowIdx}`).value = 'TOTAL';
        wsPkl.getCell(`E${totalRowIdx}`).value = sumCtns;
        wsPkl.getCell(`F${totalRowIdx}`).value = sumPairs;
        wsPkl.getCell(`I${totalRowIdx}`).value = Number(sumNW.toFixed(2));
        wsPkl.getCell(`L${totalRowIdx}`).value = Number(sumGW.toFixed(2));
        wsPkl.getCell(`N${totalRowIdx}`).value = Number(sumVol.toFixed(2));
      };

      writeBlockRowsAndTotal(firstRows, DATA_START, curTotalRow);

      let lastTotalRow = curTotalRow;
      let insertCursor = curTotalRow + 2;
      const firstTotalRowTemplate = curTotalRow;

      for (let bIdx = 1; bIdx < blocks.length; bIdx++) {
        const blk = blocks[bIdx];
        const bRows = (blk.rows || []).filter(
          (r) =>
            String(r.size ?? '').trim() !== '' ||
            Number(r.no_of_carton || 0) > 0 ||
            Number(r.quantity_pair || 0) > 0
        );

        const blockHeight = 5 + 1 + 1 + Math.max(1, bRows.length) + 1 + 1;
        wsPkl.spliceRows(insertCursor, 0, ...Array.from({ length: blockHeight }, () => []));

        for (let offset = 0; offset < 7; offset++) {
          copyRowContentAndStyle(wsPkl, META_START + offset, insertCursor + offset, MAX_COL);
        }

        wsPkl.getCell(`D${insertCursor}`).value = blk.po_number || '';
        wsPkl.getCell(`K${insertCursor}`).value = blk.wsv_po_number || '';
        wsPkl.getCell(`D${insertCursor + 1}`).value = blk.buyer_item_number || '';
        wsPkl.getCell(`D${insertCursor + 2}`).value = blk.style_description || '';
        wsPkl.getCell(`D${insertCursor + 3}`).value = blk.color_description || '';
        wsPkl.getCell(`D${insertCursor + 4}`).value = blk.gender || 'Unisex';

        const bDataStart = insertCursor + 7;
        for (let i = 0; i < Math.max(1, bRows.length); i++) {
          copyRowStyle(wsPkl, DATA_START, bDataStart + i, MAX_COL);
        }

        const bTotalRow = bDataStart + Math.max(1, bRows.length);
        copyRowStyle(wsPkl, firstTotalRowTemplate, bTotalRow, MAX_COL);

        writeBlockRowsAndTotal(bRows, bDataStart, bTotalRow);
        lastTotalRow = bTotalRow;
        insertCursor = bTotalRow + 2;
      }

      // Xoa 2 vien dung thua o dong Mark & Number
      const signRow = lastTotalRow + 2;
      for (let c = 1; c <= 17; c++) {
        wsPkl.getCell(signRow, c).border = {};
      }

      const lastPrintRow = lastTotalRow + 3;
      wsPkl.pageSetup.printArea = `A1:Q${lastPrintRow}`;
    }
  }

  return wb.xlsx.writeBuffer();
}

export async function downloadSingleShippingDoc(doc: ShippingDocRecord, returnBlob = false): Promise<{ blob: Blob; filename: string } | void> {
  const buffer = await generateShippingDocWorkbook(doc);
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const outName = `${doc.invoice_no || "shipping-doc"}_Inv-pkl.xlsx`; if (returnBlob) return { blob, filename: outName };
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = outName;
  a.click();
  URL.revokeObjectURL(url);
}
