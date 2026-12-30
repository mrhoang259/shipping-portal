import { NextRequest, NextResponse } from 'next/server';
import path from 'path';
import fs from 'fs';
import ExcelJS from 'exceljs';
import { createClient } from '@supabase/supabase-js';

export const runtime = 'nodejs';

type CartonDetailItem = {
  cartonNo: number;
  sizes: string[]; // giữ nguyên tên size gốc (M3.5, W6, 3, 7.5...)
  totalPairs: number;
};

function getCellText(cell: ExcelJS.Cell): string {
  const v = cell.value;
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') {
    if ('result' in v && v.result !== undefined && v.result !== null) return String(v.result).trim();
    if ('richText' in v && Array.isArray(v.richText)) {
      return v.richText.map((t) => t.text).join('').trim();
    }
    if ('text' in v && v.text !== undefined) return String(v.text).trim();
  }
  return String(v).trim();
}

function getCellNumber(cell: ExcelJS.Cell): number {
  const txt = getCellText(cell).replace(/,/g, '');
  const n = Number(txt);
  return Number.isFinite(n) ? n : 0;
}

function parseDetailsFromWorkbook(wb: ExcelJS.Workbook) {
  let ws: ExcelJS.Worksheet | undefined;
  let detailsTitleRow = -1;

  // Ưu tiên sheet "Template" trước, sau đó quét toàn bộ các sheet
  const orderedSheets = [
    ...wb.worksheets.filter((s) => s.name.trim().toLowerCase() === 'template'),
    ...wb.worksheets.filter((s) => s.name.trim().toLowerCase() !== 'template'),
  ];

  for (const sheet of orderedSheets) {
    for (let r = 1; r <= sheet.rowCount; r++) {
      const line: string[] = [];
      for (let col = 1; col <= 10; col++) {
        line.push(getCellText(sheet.getRow(r).getCell(col)).toLowerCase());
      }
      if (line.some((t) => t.includes('details packing list'))) {
        ws = sheet;
        detailsTitleRow = r;
        break;
      }
    }
    if (ws && detailsTitleRow !== -1) break;
  }

  if (!ws || detailsTitleRow === -1) {
    const names = wb.worksheets.map((s) => s.name).join(', ');
    throw new Error(`Không tìm thấy mục "Details packing list" trong các sheet: ${names}`);
  }

  let poNumber = '';
  let factoryPo = '';
  let buyerItem = '';
  let color = '';

  // Dòng header của bảng Details packing list thường ngay dưới dòng title (detailsTitleRow + 1)
  const headerRowIdx = detailsTitleRow + 1;
  const headerRow = ws.getRow(headerRowIdx);

  let colPo = -1;
  let colFactoryPo = -1;
  let colBuyerItem = -1;
  let colColor = -1;
  let colPairPerCarton = -1;
  let colFirstCarton = -1;
  let colLastCarton = -1;
  const sizeCols: { col: number; name: string }[] = [];

  for (let c = 1; c <= ws.columnCount; c++) {
    const raw = getCellText(headerRow.getCell(c));
    const low = raw.toLowerCase().replace(/\s+/g, ' ');
    if (!raw) continue;

    if (low.includes('customer po') || low === 'po number' || low === 'po no.' || low === 'po no') colPo = c;
    else if (low.includes('factory po')) colFactoryPo = c;
    else if (low.includes('buyer item')) colBuyerItem = c;
    else if (low === 'color' || low.includes('colour')) colColor = c;
    else if (low.includes('pair per carton')) colPairPerCarton = c;
    else if (low.includes('first carton')) colFirstCarton = c;
    else if (low.includes('last carton')) colLastCarton = c;
  }

  // Các cột size nằm giữa cột COLOR và cột Pair per carton
  if (colColor > 0 && colPairPerCarton > colColor) {
    for (let c = colColor + 1; c < colPairPerCarton; c++) {
      const sizeName = getCellText(headerRow.getCell(c));
      if (sizeName) {
        sizeCols.push({ col: c, name: sizeName });
      }
    }
  }

  if (colFirstCarton === -1 || colLastCarton === -1 || sizeCols.length === 0) {
    throw new Error('Không xác định được cột First/Last carton hoặc các cột Size trong Details packing list.');
  }

  const cartons: CartonDetailItem[] = [];

  for (let r = headerRowIdx + 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const firstCtn = Math.round(getCellNumber(row.getCell(colFirstCarton)));
    const lastCtn = Math.round(getCellNumber(row.getCell(colLastCarton)));

    if (!firstCtn && !lastCtn) {
      // Bỏ qua dòng trống hoặc dòng total cuối bảng
      continue;
    }

    const rowPo = colPo > 0 ? getCellText(row.getCell(colPo)) : '';
    const rowFpo = colFactoryPo > 0 ? getCellText(row.getCell(colFactoryPo)) : '';
    const rowBi = colBuyerItem > 0 ? getCellText(row.getCell(colBuyerItem)) : '';
    const rowCol = colColor > 0 ? getCellText(row.getCell(colColor)) : '';

    if (!poNumber && rowPo) poNumber = rowPo;
    if (!factoryPo && rowFpo) factoryPo = rowFpo;
    if (!buyerItem && rowBi) buyerItem = rowBi;
    if (!color && rowCol) color = rowCol;

    // Thu thập các size có số lượng > 0 trên dòng này
    const sizesInRow: { name: string; qty: number }[] = [];
    for (const sc of sizeCols) {
      const q = getCellNumber(row.getCell(sc.col));
      if (q > 0) sizesInRow.push({ name: sc.name, qty: q });
    }

    const pairPerCarton = colPairPerCarton > 0
      ? getCellNumber(row.getCell(colPairPerCarton))
      : sizesInRow.reduce((s, x) => s + x.qty, 0);

    const start = firstCtn || lastCtn;
    const end = lastCtn || firstCtn;

    for (let ctn = start; ctn <= end; ctn++) {
      cartons.push({
        cartonNo: ctn,
        sizes: sizesInRow.map((x) => x.name),
        totalPairs: pairPerCarton || sizesInRow.reduce((s, x) => s + x.qty, 0),
      });
    }
  }

  cartons.sort((a, b) => a.cartonNo - b.cartonNo);

  return {
    poNumber,
    factoryPo,
    buyerItem,
    color,
    totalCartons: cartons.length,
    totalPairs: cartons.reduce((s, c) => s + c.totalPairs, 0),
    cartons,
  };
}

function copyRowStyle(srcRow: ExcelJS.Row, destRow: ExcelJS.Row, maxCol: number) {
  destRow.height = srcRow.height;
  for (let c = 1; c <= maxCol; c++) {
    const srcCell = srcRow.getCell(c);
    const destCell = destRow.getCell(c);
    destCell.value = srcCell.value;
    destCell.style = JSON.parse(JSON.stringify(srcCell.style || {}));
  }
}

function writeCartonCell(
  ws: ExcelJS.Worksheet,
  rowIdx: number,
  startCol: number, // 1 for A-D, 6 for F-I
  item: CartonDetailItem | null,
  templateRowHeight: number | undefined,
  sampleStyles: Partial<ExcelJS.Style>[]
) {
  const row = ws.getRow(rowIdx);

  // Giữ nguyên 100% chiều cao dòng gốc của template
  const baseHeight = templateRowHeight || 18;
  row.height = baseHeight;

  const values: (string | number)[] = item
    ? [item.cartonNo, item.sizes.join('+'), item.totalPairs, '']
    : ['', '', '', ''];

  const border: Partial<ExcelJS.Borders> = {
    top: { style: 'thin' },
    left: { style: 'thin' },
    bottom: { style: 'thin' },
    right: { style: 'thin' },
  };

  for (let offset = 0; offset < 4; offset++) {
    const cell = row.getCell(startCol + offset);
    cell.value = values[offset];

    // Copy nguyên font/cỡ chữ/style từ dòng mẫu của template
    const baseStyle = sampleStyles[offset];
    if (baseStyle) {
      cell.style = JSON.parse(JSON.stringify(baseStyle));
    }

    cell.border = border;
    cell.alignment = {
      ...(cell.alignment || {}),
      vertical: 'middle',
      horizontal: 'center',
      wrapText: false,
      shrinkToFit: offset === 1, // tự co chữ vừa ô cho cột Size khi có 2-3 size dài (vd: M10.5+M11+M11.5)
    };
  }
}

export async function POST(req: NextRequest) {
  try {
    const body = await req.json();
    const storagePath: string = body?.storagePath || body?.file_path || '';
    const fallbackPo: string = body?.po_number || '';

    if (!storagePath) {
      return NextResponse.json({ error: 'Thiếu đường dẫn file storagePath.' }, { status: 400 });
    }

    const supabaseUrl = process.env.NEXT_PUBLIC_SUPABASE_URL;
    const supabaseKey =
      process.env.SUPABASE_SERVICE_ROLE_KEY || process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY;

    if (!supabaseUrl || !supabaseKey) {
      return NextResponse.json({ error: 'Thiếu cấu hình Supabase ENV.' }, { status: 500 });
    }

    const supabase = createClient(supabaseUrl, supabaseKey);
    const { data: blob, error: dlErr } = await supabase.storage
      .from('packing-lists')
      .download(storagePath);

    if (dlErr || !blob) {
      return NextResponse.json(
        { error: `Không tải được file gốc từ Storage: ${dlErr?.message || 'Empty file'}` },
        { status: 404 }
      );
    }

    const srcBuf = Buffer.from(await blob.arrayBuffer());
    const srcWb = new ExcelJS.Workbook();
    await srcWb.xlsx.load(srcBuf as unknown as ExcelJS.Buffer);

    const parsed = parseDetailsFromWorkbook(srcWb);

    const templatePath = path.join(process.cwd(), 'public', 'templates', 'packing-details.xlsx');
    if (!fs.existsSync(templatePath)) {
      return NextResponse.json(
        { error: 'Không tìm thấy template tại public/templates/packing-details.xlsx' },
        { status: 500 }
      );
    }

    const outWb = new ExcelJS.Workbook();
    await outWb.xlsx.readFile(templatePath);
    const ws = outWb.getWorksheet('Details') || outWb.worksheets[0];

    // Điền PO BREAKDOWN
    ws.getCell('B5').value = parsed.poNumber || fallbackPo;
    ws.getCell('F5').value = parsed.factoryPo;
    ws.getCell('B7').value = parsed.color;
    ws.getCell('F7').value = parsed.buyerItem;
    ws.getCell('B9').value = parsed.totalCartons;
    ws.getCell('F9').value = parsed.totalPairs;

    // Lấy chiều cao và style mẫu từ dòng 13 của template (nơi bắt đầu dữ liệu)
    const DATA_START_ROW = 13;
    const ROWS_PER_PAGE = 30; // Dòng 13..43 (khớp printTitleRows 1:12 lặp ở mọi trang in A4)

    const sampleRow = ws.getRow(DATA_START_ROW);
    const templateRowHeight = sampleRow.height || 18;
    const sampleLeftStyles = [1, 2, 3, 4].map((col) =>
      JSON.parse(JSON.stringify(sampleRow.getCell(col).style || {}))
    );
    const sampleRightStyles = [6, 7, 8, 9].map((col) =>
      JSON.parse(JSON.stringify(sampleRow.getCell(col).style || {}))
    );

    const cartons = parsed.cartons;
    let cursor = 0;
    let pageIdx = 0;
    let lastRowWritten = DATA_START_ROW - 1;

    while (cursor < cartons.length) {
      const pageStartRow = DATA_START_ROW + pageIdx * ROWS_PER_PAGE;

      // Chèn page break cứng sau mỗi trang trước khi sang trang mới
      if (pageIdx > 0) {
        ws.getRow(pageStartRow - 1).addPageBreak();
      }

      const leftSlice = cartons.slice(cursor, cursor + ROWS_PER_PAGE);
      cursor += leftSlice.length;

      const rightSlice = cartons.slice(cursor, cursor + ROWS_PER_PAGE);
      cursor += rightSlice.length;

      // Số dòng cần kẻ khung trên trang này: lấy bằng số dòng của bên trái để cân đối cả 2 nửa
      const rowsToDraw = leftSlice.length;

      for (let i = 0; i < rowsToDraw; i++) {
        const rIdx = pageStartRow + i;
        const leftItem = leftSlice[i] || null;
        const rightItem = rightSlice[i] || null;

        writeCartonCell(ws, rIdx, 1, leftItem, templateRowHeight, sampleLeftStyles);
        writeCartonCell(ws, rIdx, 6, rightItem, templateRowHeight, sampleRightStyles);
        lastRowWritten = rIdx;
      }

      pageIdx++;
    }

    // Giữ nguyên Print Titles (lặp phần đầu của PKL từ dòng 1..12 ở mọi trang)
    ws.pageSetup.printTitlesRow = '1:12';
    // Mở rộng vùng in bao trọn tất cả các dòng đã ghi
    ws.pageSetup.printArea = `A1:I${Math.max(42, lastRowWritten)}`;

    const outBuf = await outWb.xlsx.writeBuffer();
    const safePo = (parsed.poNumber || fallbackPo || 'PO').replace(/[^a-zA-Z0-9_-]/g, '_');

    return new NextResponse(new Uint8Array(outBuf), {
      status: 200,
      headers: {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename="PKL_Details_${safePo}.xlsx"`,
      },
    });
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : 'Lỗi không xác định khi export Packing Details';
    console.error('[export-details]', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
