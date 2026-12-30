import { NextRequest, NextResponse } from 'next/server';
import { promises as fs } from 'fs';
import path from 'path';
import ExcelJS from 'exceljs';
import { PDFDocument, StandardFonts, rgb, PDFFont } from 'pdf-lib';

export const runtime = 'nodejs';
export const maxDuration = 60;

// A4 Portrait: 595.28 x 841.89 pt
const A4_W = 595.28;
const A4_H = 841.89;
const MARGIN_X = 22;
const MARGIN_Y = 22;

function cleanText(val: ExcelJS.CellValue): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined && val.result !== null) {
      return cleanText(val.result as ExcelJS.CellValue);
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((r) => r.text || '').join('');
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text;
    }
    if (val instanceof Date) {
      const dd = String(val.getDate()).padStart(2, '0');
      const mm = String(val.getMonth() + 1).padStart(2, '0');
      const yyyy = val.getFullYear();
      return `${dd}/${mm}/${yyyy}`;
    }
  }
  return String(val);
}

function wrapLines(text: string, font: PDFFont, size: number, maxWidth: number): string[] {
  const safeMaxW = Math.max(8, maxWidth);
  const rawLines = text.split(/\r?\n/);
  const result: string[] = [];
  for (const raw of rawLines) {
    const trimmed = raw.trimEnd();
    if (!trimmed) {
      result.push('');
      continue;
    }
    const words = trimmed.split(/\s+/);
    let current = '';
    for (const w of words) {
      const candidate = current ? `${current} ${w}` : w;
      if (font.widthOfTextAtSize(candidate, size) <= safeMaxW || !current) {
        current = candidate;
      } else {
        result.push(current);
        current = w;
      }
    }
    if (current) result.push(current);
  }
  return result;
}

function hasBorderSide(side?: Partial<ExcelJS.Border>): boolean {
  return Boolean(side && side.style);
}

async function renderWorkbookToPdf(xlsxBuf: Buffer, stampBytes: Buffer | null): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(xlsxBuf as any);

  const pdfDoc = await PDFDocument.create();
  const fontRegular = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

  const stampImg = stampBytes ? await pdfDoc.embedPng(stampBytes) : null;
  // Kích thước đã căn chuẩn 1:1 trên giấy A4 (base 180pt, ngang -1.5pt, cao -2pt)
  const stampW = 180 - 1.5;
  const stampH = stampImg ? 180 * (stampImg.height / stampImg.width) - 2 : 0;

  for (const ws of wb.worksheets) {
    const maxRow = ws.rowCount;
    const maxCol = ws.columnCount;
    if (maxRow === 0 || maxCol === 0) continue;

    // Thu thập vùng merge (chỉ render từ ô góc trên-trái)
    const masterMap = new Map<string, { r1: number; c1: number; r2: number; c2: number }>();
    const skipSet = new Set<string>();
    const merges = (ws.model.merges || []) as string[];
    for (const range of merges) {
      const [a, b] = range.split(':');
      if (!a || !b) continue;
      const ca = ws.getCell(a);
      const cb = ws.getCell(b);
      const r1 = Math.min(Number(ca.row), Number(cb.row));
      const c1 = Math.min(Number(ca.col), Number(cb.col));
      const r2 = Math.max(Number(ca.row), Number(cb.row));
      const c2 = Math.max(Number(ca.col), Number(cb.col));
      masterMap.set(`${r1},${c1}`, { r1, c1, r2, c2 });
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          if (r !== r1 || c !== c1) skipSet.add(`${r},${c}`);
        }
      }
    }

    // Tính độ rộng cột và scale vừa khít chiều ngang A4
    const rawColWidths: number[] = [];
    for (let c = 1; c <= maxCol; c++) {
      const col = ws.getColumn(c);
      const wChars = col.hidden ? 0 : (col.width || 10);
      rawColWidths.push(wChars * 5.6);
    }
    const totalRawW = rawColWidths.reduce((s, v) => s + v, 0) || 1;
    const availW = A4_W - MARGIN_X * 2;
    const scale = Math.min(1, availW / totalRawW);
    const colWidths = rawColWidths.map((w) => w * scale);
    const colX: number[] = [MARGIN_X];
    for (let c = 0; c < maxCol; c++) colX.push(colX[c] + colWidths[c]);

    const getBaseRowH = (r: number) => {
      const row = ws.getRow(r);
      if (row.hidden) return 0;
      return Math.max(10, (row.height || 14.5) * scale);
    };

    // PASS 1: Tính trước chiều cao thực tế từng dòng (auto-fit) để không bao giờ bị đè chữ
    const rowHeights: number[] = new Array(maxRow + 1).fill(0);
    for (let r = 1; r <= maxRow; r++) {
      rowHeights[r] = getBaseRowH(r);
    }

    const padX = 2.5;
    const padY = 2;

    for (let r = 1; r <= maxRow; r++) {
      if (rowHeights[r] <= 0) continue;
      for (let c = 1; c <= maxCol; c++) {
        const key = `${r},${c}`;
        if (skipSet.has(key)) continue;
        const m = masterMap.get(key) || { r1: r, c1: c, r2: r, c2: c };
        const cell = ws.getCell(r, c);
        const rawText = cleanText(cell.value).trim();
        if (!rawText) continue;

        const isBold = Boolean(cell.font?.bold);
        const font = isBold ? fontBold : fontRegular;
        const fontSize = Math.max(5.5, Math.min(13, (cell.font?.size || 9) * scale * 0.96));
        const lineH = fontSize * 1.22;

        // Cho phép tràn ngang nếu các ô bên phải cùng dòng trống (chỉ áp dụng cho ô không merge hoặc header không viền)
        let boxW = colX[m.c2] - colX[m.c1 - 1];
        const wrapText = cell.alignment?.wrapText !== false;
        if (!wrapText && m.r1 === m.r2) {
          let cc = m.c2 + 1;
          while (cc <= maxCol && !skipSet.has(`${r},${cc}`) && !cleanText(ws.getCell(r, cc).value).trim()) {
            boxW += colWidths[cc - 1];
            cc++;
          }
        }

        const lines = wrapLines(rawText, font, fontSize, Math.max(8, boxW - padX * 2));
        const neededH = lines.length * lineH + padY * 2;

        if (m.r1 === m.r2) {
          if (neededH > rowHeights[r]) rowHeights[r] = neededH;
        } else {
          let currentSpanH = 0;
          for (let rr = m.r1; rr <= m.r2; rr++) currentSpanH += rowHeights[rr];
          if (neededH > currentSpanH) {
            const extra = neededH - currentSpanH;
            rowHeights[m.r2] += extra;
          }
        }
      }
    }

    // PASS 2: Vẽ lên PDF với chiều cao dòng đã được auto-fit
    let page = pdfDoc.addPage([A4_W, A4_H]);
    let curY = A4_H - MARGIN_Y;
    let anchor: { page: typeof page; x: number; y: number } | null = null;

    for (let r = 1; r <= maxRow; r++) {
      const rowH = rowHeights[r];
      if (rowH <= 0) continue;

      if (curY - rowH < MARGIN_Y) {
        page = pdfDoc.addPage([A4_W, A4_H]);
        curY = A4_H - MARGIN_Y;
      }

      const rowTop = curY;
      const rowBottom = curY - rowH;

      for (let c = 1; c <= maxCol; c++) {
        const key = `${r},${c}`;
        if (skipSet.has(key)) continue;

        const m = masterMap.get(key) || { r1: r, c1: c, r2: r, c2: c };
        const x = colX[m.c1 - 1];
        const w = colX[m.c2] - colX[m.c1 - 1];
        let h = 0;
        for (let rr = m.r1; rr <= m.r2; rr++) h += rowHeights[rr];
        const yTop = rowTop;
        const yBottom = yTop - h;

        const cell = ws.getCell(r, c);
        const border = cell.border || {};

        // Vẽ viền ô
        const lineColor = rgb(0.15, 0.15, 0.15);
        const thickness = 0.5;
        if (hasBorderSide(border.top)) {
          page.drawLine({ start: { x, y: yTop }, end: { x: x + w, y: yTop }, thickness, color: lineColor });
        }
        if (hasBorderSide(border.bottom)) {
          page.drawLine({ start: { x, y: yBottom }, end: { x: x + w, y: yBottom }, thickness, color: lineColor });
        }
        if (hasBorderSide(border.left)) {
          page.drawLine({ start: { x, y: yTop }, end: { x, y: yBottom }, thickness, color: lineColor });
        }
        if (hasBorderSide(border.right)) {
          page.drawLine({ start: { x, y: yTop }, end: { x: x + w, y: yBottom }, thickness, color: lineColor });
        }

        const rawText = cleanText(cell.value).trim();
        if (!rawText) continue;

        // Dò ô WHISTLING SCIF để đóng dấu (luôn chọn ô thấp nhất để không nhầm header đầu trang)
        const upper = rawText.toUpperCase();
        if (upper.includes('WHISTLING') && upper.includes('SCIF')) {
          anchor = { page, x, y: yBottom };
        }

        const isBold = Boolean(cell.font?.bold);
        const font = isBold ? fontBold : fontRegular;
        const fontSize = Math.max(5.5, Math.min(13, (cell.font?.size || 9) * scale * 0.96));
        const lineH = fontSize * 1.22;

        let drawBoxW = w;
        const wrapText = cell.alignment?.wrapText !== false;
        if (!wrapText && m.r1 === m.r2) {
          let cc = m.c2 + 1;
          while (cc <= maxCol && !skipSet.has(`${r},${cc}`) && !cleanText(ws.getCell(r, cc).value).trim()) {
            drawBoxW += colWidths[cc - 1];
            cc++;
          }
        }

        const lines = wrapLines(rawText, font, fontSize, Math.max(8, drawBoxW - padX * 2));
        const textBlockH = lines.length * lineH;

        const vAlign = cell.alignment?.vertical || 'middle';
        let startY = yTop - padY - fontSize;
        if (vAlign === 'middle') {
          startY = yBottom + (h + textBlockH) / 2 - fontSize - 0.5;
        } else if (vAlign === 'bottom') {
          startY = yBottom + padY + textBlockH - fontSize;
        }

        const hAlign = cell.alignment?.horizontal || 'left';
        lines.forEach((ln, idx) => {
          const ly = startY - idx * lineH;
          if (ly < yBottom - 1) return;
          const tw = font.widthOfTextAtSize(ln, fontSize);
          let lx = x + padX;
          if (hAlign === 'center') lx = x + (drawBoxW - tw) / 2;
          else if (hAlign === 'right') lx = x + drawBoxW - tw - padX;
          try {
            page.drawText(ln, { x: lx, y: ly, size: fontSize, font, color: rgb(0, 0, 0) });
          } catch {
            // Bỏ qua ký tự Unicode không nằm trong WinAnsiEncoding của Helvetica chuẩn
          }
        });
      }

      curY = rowBottom;
    }

    // Đóng dấu ngay dưới ô WHISTLING SCIF của sheet hiện tại
    if (stampImg && anchor) {
      const { width, height } = anchor.page.getSize();
      if (anchor.y < height * 0.85) {
        const sx = Math.min(Math.max(20, anchor.x + 10), width - stampW - 10);
        const sy = Math.max(15, anchor.y - stampH - 4);
        anchor.page.drawImage(stampImg, {
          x: sx,
          y: sy,
          width: stampW,
          height: stampH,
        });
      }
    }
  }

  const outBytes = await pdfDoc.save();
  return Buffer.from(outBytes);
}

export async function POST(req: NextRequest) {
  try {
    const form = await req.formData();
    const file = form.get('file') as File | null;
    if (!file) {
      return NextResponse.json({ error: 'Missing file' }, { status: 400 });
    }
    const withSignature = String(form.get('withSignature') || '0') === '1';
    const rawName = (file.name || 'document.xlsx').replace(/\.xlsx$/i, '') + '.pdf';
    const buf = Buffer.from(await file.arrayBuffer());

    let stampBytes: Buffer | null = null;
    if (withSignature) {
      try {
        const stampPath = path.join(process.cwd(), 'public', 'stamp.png');
        stampBytes = await fs.readFile(stampPath);
      } catch {
        stampBytes = null;
      }
    }

    const pdfBuf = await renderWorkbookToPdf(buf, stampBytes);

    return new NextResponse(new Uint8Array(pdfBuf), {
      status: 200,
      headers: {
        'Content-Type': 'application/pdf',
        'Content-Disposition': `attachment; filename="${encodeURIComponent(rawName)}"`,
      },
    });
  } catch (err: any) {
    console.error('export-pdf error:', err);
    return NextResponse.json(
      { error: err?.message || 'PDF export failed' },
      { status: 500 }
    );
  }
}
