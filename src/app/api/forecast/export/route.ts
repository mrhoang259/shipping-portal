import { NextRequest, NextResponse } from 'next/server';
import ExcelJS from 'exceljs';
import { createClient } from '@supabase/supabase-js';

const MONTHS = ['01', '02', '03', '04', '05', '06', '07', '08', '09', '10', '11', '12'];
const MONTH_LABELS = ['JAN -', 'FEB-', 'MAR-', 'APRIL-', 'MAY-', 'JUNE -', 'JULY-', 'AUG-', 'SEP-', 'OCT-', 'NOV-', 'DEC-'];

function splitStyleParts(styleName: string) {
  const parts = String(styleName || '').split('|').map((s) => s.trim());
  if (parts.length >= 3) return { model: parts[0], item: parts[1], color: parts.slice(2).join(' | ') };
  if (parts.length === 2) return { model: parts[0], item: parts[1], color: '' };
  return { model: styleName, item: '', color: '' };
}

function getModelGroupKey(model: string) {
  return model.replace(/\s+(Men|Women)$/i, '').trim();
}

export async function GET(req: NextRequest) {
  const { searchParams } = new URL(req.url);
  const yearsParam = searchParams.get('years') || '2027';
  const buyerFilter = (searchParams.get('buyer') || 'ALL').toUpperCase();
  const years = yearsParam.split(',').map((y) => y.trim()).filter(Boolean).sort();

  const supabase = createClient(
    process.env.NEXT_PUBLIC_SUPABASE_URL!,
    process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY!
  );

  const allKeys = years.flatMap((y) => MONTHS.map((m) => `${y}-${m}`));
  const { data, error } = await supabase
    .from('style_forecasts')
    .select('*')
    .in('month_key', allKeys);

  if (error) {
    return NextResponse.json({ error: error.message }, { status: 500 });
  }

  type RowObj = {
    key: string;
    buyer: string;
    model: string;
    item: string;
    color: string;
    months: Record<string, number>;
  };

  const map = new Map<string, RowObj>();
  for (const r of data || []) {
    const b = String(r.buyer_name || '').trim().toUpperCase();
    const s = String(r.style_name || '').trim();
    if (!b || !s) continue;
    if (buyerFilter !== 'ALL' && b !== buyerFilter) continue;
    const k = `${b}||${s}`;
    const { model, item, color } = splitStyleParts(s);
    const ex = map.get(k) || { key: k, buyer: b, model, item, color, months: {} };
    ex.months[r.month_key] = Number(r.forecast_qty) || 0;
    map.set(k, ex);
  }

  const allRows = Array.from(map.values()).sort((a, b) => {
    if (a.buyer !== b.buyer) {
      if (a.buyer === 'ON') return -1;
      if (b.buyer === 'ON') return 1;
      return a.buyer.localeCompare(b.buyer);
    }
    const gA = getModelGroupKey(a.model);
    const gB = getModelGroupKey(b.model);
    if (gA !== gB) return gA.localeCompare(gB);
    if (a.model !== b.model) return a.model.localeCompare(b.model);
    return a.item.localeCompare(b.item);
  });

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Forecast', {
    views: [{ showGridLines: true }],
  });

  ws.columns = [
    { width: 10 }, // A BUYER
    { width: 28 }, // B MODEL
    { width: 16 }, // C ITEM
    { width: 22 }, // D COLOR
    ...MONTHS.map(() => ({ width: 10.5 })), // E..P
    { width: 13 }, // Q TOTAL
  ];

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    left: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    right: { style: 'thin', color: { argb: 'FFD9D9D9' } },
  };

  let curRow = 1;

  for (let yIdx = 0; yIdx < years.length; yIdx++) {
    const yr = years[yIdx];
    const yrMonthKeys = MONTHS.map((m) => `${yr}-${m}`);
    const yrRows = allRows.filter((r) => yrMonthKeys.some((mk) => (r.months[mk] || 0) > 0));

    if (yIdx > 0) curRow += 1; // dong trong giua cac nam

    // Title
    ws.mergeCells(curRow, 1, curRow, 17);
    const titleCell = ws.getCell(curRow, 1);
    titleCell.value = `WSV ORDER FORECAST ${yr}`;
    titleCell.font = { name: 'Calibri', size: 16, bold: true, color: { argb: 'FF000000' } };
    titleCell.alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getRow(curRow).height = 28;
    curRow += 2;

    // Header row
    const headerValues = [
      'BUYER',
      'MODEL',
      'ITEM',
      yr === '2026' ? 'COLOR | Exgo' : 'COLOR',
      ...MONTH_LABELS.map((l) => `${l}${yr.slice(2)}`),
      'TOTAL',
    ];
    const headerRow = ws.getRow(curRow);
    headerRow.height = 22;
    headerValues.forEach((val, idx) => {
      const cell = headerRow.getCell(idx + 1);
      cell.value = val;
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B1F3A' } };
      cell.alignment = { horizontal: idx >= 4 ? 'right' : 'left', vertical: 'middle' };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF0B1F3A' } },
        bottom: { style: 'thin', color: { argb: 'FF0B1F3A' } },
      };
    });
    curRow++;

    // Group rows by model
    const groups: Array<{ buyer: string; modelLabel: string; items: RowObj[] }> = [];
    const gMap = new Map<string, typeof groups[number]>();
    for (const r of yrRows) {
      const mLabel = getModelGroupKey(r.model);
      const gk = `${r.buyer}||${mLabel}`;
      let g = gMap.get(gk);
      if (!g) {
        g = { buyer: r.buyer, modelLabel: mLabel, items: [] };
        gMap.set(gk, g);
        groups.push(g);
      }
      g.items.push(r);
    }

    const totalRowNums: number[] = [];

    for (const g of groups) {
      const groupStartRow = curRow;
      for (const r of g.items) {
        const row = ws.getRow(curRow);
        row.height = 19;
        row.getCell(1).value = r.buyer;
        row.getCell(1).font = { name: 'Calibri', size: 10, bold: true };
        row.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };

        row.getCell(2).value = r.model;
        row.getCell(3).value = r.item || '';
        row.getCell(4).value = r.color || '';

        yrMonthKeys.forEach((mk, mIdx) => {
          const q = r.months[mk] || 0;
          const c = row.getCell(5 + mIdx);
          c.value = q === 0 ? null : q;
          c.numFmt = '#,##0;-#,##0;"-"';
          c.alignment = { horizontal: 'right', vertical: 'middle' };
        });

        const totCell = row.getCell(17);
        totCell.value = { formula: `SUM(E${curRow}:P${curRow})` };
        totCell.numFmt = '#,##0;-#,##0;"-"';
        totCell.font = { name: 'Calibri', size: 10, bold: true };
        totCell.alignment = { horizontal: 'right', vertical: 'middle' };

        for (let c = 1; c <= 17; c++) row.getCell(c).border = thinBorder;
        curRow++;
      }

      const groupEndRow = curRow - 1;
      if (groupEndRow > groupStartRow) {
        ws.mergeCells(groupStartRow, 1, groupEndRow, 1);
      }

      // Subtotal row
      const subRow = ws.getRow(curRow);
      subRow.height = 20;
      subRow.getCell(2).value = `Total ${g.modelLabel}`;
      for (let c = 1; c <= 17; c++) {
        const cell = subRow.getCell(c);
        cell.font = { name: 'Calibri', size: 10, bold: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9D9D9' } };
        cell.border = thinBorder;
      }
      for (let mIdx = 0; mIdx < 12; mIdx++) {
        const colLetter = ws.getColumn(5 + mIdx).letter;
        const c = subRow.getCell(5 + mIdx);
        c.value = { formula: `SUM(${colLetter}${groupStartRow}:${colLetter}${groupEndRow})` };
        c.numFmt = '#,##0;-#,##0;"-"';
        c.alignment = { horizontal: 'right', vertical: 'middle' };
      }
      const subTot = subRow.getCell(17);
      subTot.value = { formula: `SUM(E${curRow}:P${curRow})` };
      subTot.numFmt = '#,##0;-#,##0;"-"';
      subTot.alignment = { horizontal: 'right', vertical: 'middle' };

      totalRowNums.push(curRow);
      curRow++;
    }

    // Grand total row
    const grandRow = ws.getRow(curRow);
    grandRow.height = 23;
    grandRow.getCell(1).value = 'GRAND TOTAL';
    ws.mergeCells(curRow, 1, curRow, 4);
    for (let c = 1; c <= 17; c++) {
      const cell = grandRow.getCell(c);
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B1F3A' } };
      cell.alignment = { horizontal: c >= 5 ? 'right' : 'center', vertical: 'middle' };
    }
    for (let mIdx = 0; mIdx < 12; mIdx++) {
      const colLetter = ws.getColumn(5 + mIdx).letter;
      const c = grandRow.getCell(5 + mIdx);
      c.value =
        totalRowNums.length > 0
          ? { formula: totalRowNums.map((rn) => `${colLetter}${rn}`).join('+') }
          : 0;
      c.numFmt = '#,##0;-#,##0;"-"';
    }
    const gTot = grandRow.getCell(17);
    gTot.value = { formula: `SUM(E${curRow}:P${curRow})` };
    gTot.numFmt = '#,##0;-#,##0;"-"';
    curRow += 2;
  }

  const buffer = await wb.xlsx.writeBuffer();
  const fileName = `WSV_ORDER_FORECAST_${years.join('_')}.xlsx`;

  return new NextResponse(buffer, {
    status: 200,
    headers: {
      'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'Content-Disposition': `attachment; filename="${fileName}"`,
    },
  });
}
