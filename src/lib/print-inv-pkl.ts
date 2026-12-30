import ExcelJS from 'exceljs';

function cellToText(val: ExcelJS.CellValue): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined && val.result !== null) {
      return cellToText(val.result as ExcelJS.CellValue);
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((r) => r.text || '').join('');
    }
    if ('text' in val && typeof val.text === 'string') return val.text;
    if (val instanceof Date) {
      const dd = String(val.getDate()).padStart(2, '0');
      const mm = String(val.getMonth() + 1).padStart(2, '0');
      const yyyy = val.getFullYear();
      return `${dd}/${mm}/${yyyy}`;
    }
    return '';
  }
  return String(val);
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function hasBorder(side?: Partial<ExcelJS.Border>): boolean {
  return Boolean(side && side.style);
}

export async function printWorkbookAsA4Pdf(
  xlsxInput: Blob | ArrayBuffer,
  options: { withSignature?: boolean; title?: string } = {}
): Promise<void> {
  const { withSignature = true, title = 'Invoice & Packing List' } = options;
  const buf = xlsxInput instanceof Blob ? await xlsxInput.arrayBuffer() : xlsxInput;

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);

  const stampUrl = `${window.location.origin}/stamp.png`;
  const sheetsHtml: string[] = [];

  for (const ws of wb.worksheets) {
    const maxRow = ws.rowCount;
    const maxCol = ws.columnCount;
    if (maxRow === 0 || maxCol === 0) continue;

    // Thu thập vùng merge (rowSpan / colSpan)
    const spanMap = new Map<string, { r1: number; c1: number; r2: number; c2: number }>();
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
      spanMap.set(`${r1},${c1}`, { r1, c1, r2, c2 });
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          if (r !== r1 || c !== c1) skipSet.add(`${r},${c}`);
        }
      }
    }

    // Tính tỷ lệ độ rộng cột (%)
    const colWidths: number[] = [];
    for (let c = 1; c <= maxCol; c++) {
      const col = ws.getColumn(c);
      colWidths.push(col.hidden ? 0 : (col.width || 10));
    }
    const totalW = colWidths.reduce((s, v) => s + v, 0) || 1;

    const colgroup = colWidths
      .map((w) => `<col style="width:${((w / totalW) * 100).toFixed(2)}%;">`)
      .join('');

    // Tìm dòng WHISTLING SCIF thấp nhất để chèn con dấu ngay bên dưới
    let stampRow = -1;
    let stampCol = -1;
    if (withSignature) {
      for (let r = 1; r <= maxRow; r++) {
        for (let c = 1; c <= maxCol; c++) {
          const t = cellToText(ws.getCell(r, c).value).toUpperCase();
          if (t.includes('WHISTLING') && t.includes('SCIF')) {
            stampRow = r;
            stampCol = c;
          }
        }
      }
    }

    const rowsHtml: string[] = [];
    for (let r = 1; r <= maxRow; r++) {
      const row = ws.getRow(r);
      if (row.hidden) continue;

      const tds: string[] = [];
      for (let c = 1; c <= maxCol; c++) {
        const key = `${r},${c}`;
        if (skipSet.has(key)) continue;

        const m = spanMap.get(key);
        const rowspan = m ? m.r2 - m.r1 + 1 : 1;
        const colspan = m ? m.c2 - m.c1 + 1 : 1;
        const cell = ws.getCell(r, c);
        const rawText = cellToText(cell.value);
        const safeText = escapeHtml(rawText).replace(/\r?\n/g, '<br/>');

        const b = cell.border || {};
        const styles: string[] = [
          hasBorder(b.top) ? 'border-top:1px solid #222' : '',
          hasBorder(b.right) ? 'border-right:1px solid #222' : '',
          hasBorder(b.bottom) ? 'border-bottom:1px solid #222' : '',
          hasBorder(b.left) ? 'border-left:1px solid #222' : '',
          cell.font?.bold ? 'font-weight:700' : '',
          cell.font?.italic ? 'font-style:italic' : '',
          cell.alignment?.horizontal ? `text-align:${cell.alignment.horizontal}` : 'text-align:left',
          cell.alignment?.vertical ? `vertical-align:${cell.alignment.vertical}` : 'vertical-align:middle',
          'padding:2px 3px',
          'word-break:normal',
        ].filter(Boolean);

        const isStampAnchor = withSignature && r === stampRow && c === stampCol;
        const stampHtml = isStampAnchor
          ? `<div style="margin-top:4px;"><img src="${stampUrl}" alt="Stamp" style="width:178.5pt;height:auto;display:inline-block;" /></div>`
          : '';

        const attrSpan =
          (rowspan > 1 ? ` rowspan="${rowspan}"` : '') +
          (colspan > 1 ? ` colspan="${colspan}"` : '');

        tds.push(`<td${attrSpan} style="${styles.join(';')}">${safeText}${stampHtml}</td>`);
      }

      const rowH = row.height ? ` style="height:${Math.max(12, row.height * 0.95)}pt"` : '';
      rowsHtml.push(`<tr${rowH}>${tds.join('')}</tr>`);
    }

    sheetsHtml.push(`
      <section class="sheet-page">
        <table class="doc-table">
          <colgroup>${colgroup}</colgroup>
          <tbody>${rowsHtml.join('')}</tbody>
        </table>
      </section>
    `);
  }

  const html = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <title>${escapeHtml(title)}</title>
  <style>
    @page {
      size: A4 portrait;
      margin: 10mm;
    }
    * {
      box-sizing: border-box;
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
    }
    body {
      margin: 0;
      padding: 0;
      font-family: Arial, Helvetica, sans-serif;
      font-size: 8.5pt;
      color: #000;
      background: #fff;
    }
    .sheet-page {
      page-break-after: always;
      break-after: page;
    }
    .sheet-page:last-child {
      page-break-after: auto;
      break-after: auto;
    }
    .doc-table {
      width: 100%;
      border-collapse: collapse;
      table-layout: fixed;
    }
    .doc-table td {
      font-size: 8pt;
      line-height: 1.25;
      overflow-wrap:break-word;
    }
    @media screen {
      body {
        background: #e5e7eb;
        padding: 16px;
      }
      .sheet-page {
        width: 210mm;
        min-height: 297mm;
        margin: 0 auto 16px;
        padding: 10mm;
        background: #fff;
        box-shadow: 0 2px 12px rgba(0,0,0,0.15);
      }
      .print-toolbar {
        position: sticky;
        top: 0;
        z-index: 99;
        text-align: center;
        margin-bottom: 12px;
      }
      .print-toolbar button {
        padding: 8px 18px;
        font-size: 14px;
        font-weight: 600;
        background: #0f766e;
        color: #fff;
        border: none;
        border-radius: 6px;
        cursor: pointer;
      }
    }
    @media print {
      .print-toolbar {
        display: none !important;
      }
    }
  </style>
</head>
<body>
  <div class="print-toolbar">
    <button onclick="window.print()">In / Lưu PDF (A4)</button>
  </div>
  ${sheetsHtml.join('\n')}
  
</body>
</html>`;

  const htmlBlob = new Blob([html], { type: 'text/html;charset=utf-8' });
  const blobUrl = URL.createObjectURL(htmlBlob);
  const win = window.open(blobUrl, '_blank', 'width=1024,height=820');
  if (!win) {
    URL.revokeObjectURL(blobUrl);
    alert('Trình duyệt đang chặn popup. Vui lòng cho phép mở popup để in/lưu PDF.');
    return;
  }
  setTimeout(() => URL.revokeObjectURL(blobUrl), 60_000);
}
