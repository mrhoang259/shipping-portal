import { pathToFileURL } from 'url';
import { NextRequest, NextResponse } from 'next/server';
import { promises as fs } from 'fs';
import path from 'path';
import os from 'os';
import { execFile } from 'child_process';
import { promisify } from 'util';
import { PDFDocument } from 'pdf-lib';

const execFileAsync = promisify(execFile);

export const runtime = 'nodejs';

export async function POST(req: NextRequest) {
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'exp-pdf-'));
  const xlsxPath = path.join(tmpDir, 'input.xlsx');
  const pdfPath = path.join(tmpDir, 'output.pdf');

  try {
    const form = await req.formData();
    const file = form.get('file') as File | null;
    if (!file) {
      return NextResponse.json({ error: 'Missing file' }, { status: 400 });
    }
    const withSignature = String(form.get('withSignature') || '0') === '1';
    const rawName = (file.name || 'document.xlsx').replace(/\.xlsx$/i, '') + '.pdf';

    const buf = Buffer.from(await file.arrayBuffer());
    await fs.writeFile(xlsxPath, buf);

    const stampPath = path.join(process.cwd(), 'public', 'stamp.png');
    let hasStamp = false;
    try {
      await fs.access(stampPath);
      hasStamp = withSignature;
    } catch {
      hasStamp = false;
    }

    const escXlsx = xlsxPath.replace(/'/g, "''");
    const escPdf = pdfPath.replace(/'/g, "''");

    const psLines = [
      "$ErrorActionPreference = 'Stop'",
      "$excel = New-Object -ComObject Excel.Application",
      "$excel.Visible = $false",
      "$excel.DisplayAlerts = $false",
      "try {",
      `  $wb = $excel.Workbooks.Open('${escXlsx}')`,
      "  foreach ($ws in $wb.Worksheets) { try { $ws.PageSetup.PaperSize = 9 } catch {} }",
      `  $wb.ExportAsFixedFormat(0, '${escPdf}', 0, $true, $false)`,
      "  $wb.Close($false)",
      "} finally {",
      "  $excel.Quit()",
      "  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null",
      "}"
    ];

    await execFileAsync('powershell.exe', [
      '-NoProfile',
      '-NonInteractive',
      '-Command',
      psLines.join('; '),
    ]);

    let pdfBuf = await fs.readFile(pdfPath);

    if (hasStamp) {
      try {
        const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
        if (pdfjs.GlobalWorkerOptions) {
          const workerPath = path.join(
            process.cwd(),
            'node_modules',
            'pdfjs-dist',
            'legacy',
            'build',
            'pdf.worker.mjs'
          );
          pdfjs.GlobalWorkerOptions.workerSrc = pathToFileURL(workerPath).href;
        }
        const loadingTask = pdfjs.getDocument({
          data: new Uint8Array(pdfBuf),
          useSystemFonts: true,
          disableFontFace: true,
          isEvalSupported: false,
        });
        const pdfjsDoc = await loadingTask.promise;

        const pdfDoc = await PDFDocument.load(pdfBuf);
        const stampBytes = await fs.readFile(stampPath);
        const stampImg = await pdfDoc.embedPng(stampBytes);

        // Kích thước thực tế cố định trên giấy A4 (148pt ~ 5.2cm cả viền + chữ ký)
        const baseWidthPt = 180;
        const baseHeightPt = baseWidthPt * (stampImg.height / stampImg.width);
        const targetWidthPt = baseWidthPt - 1.5;
        const targetHeightPt = baseHeightPt - 2;
        const pages = pdfDoc.getPages();

        for (let i = 1; i <= pdfjsDoc.numPages; i++) {
          const jsPage = await pdfjsDoc.getPage(i);
          const content = await jsPage.getTextContent();

          // Gom text theo cùng dòng (làm tròn y) và ghi riêng x của mảnh chữ WHISTLING để không bị kéo sang trái bởi "Mark & Number"
          const lineMap = new Map<number, { text: string; targetX: number | null; fallbackX: number; y: number }>();
          for (const item of content.items as Array<{ str?: string; transform?: number[] }>) {
            if (!item.str || !item.transform) continue;
            const x = item.transform[4];
            const y = item.transform[5];
            const upper = item.str.toUpperCase();
            const isTarget = upper.includes('WHISTLING') || upper.includes('SCIF');
            const key = Math.round(y / 3) * 3;
            const prev = lineMap.get(key);
            if (!prev) {
              lineMap.set(key, {
                text: item.str,
                targetX: isTarget ? x : null,
                fallbackX: x,
                y,
              });
            } else {
              prev.text += ' ' + item.str;
              if (upper.includes('WHISTLING')) {
                prev.targetX = x;
              } else if (prev.targetX === null && upper.includes('SCIF')) {
                prev.targetX = x;
              }
              if (x > prev.fallbackX) prev.fallbackX = x;
            }
          }

          let match: { x: number; y: number } | null = null;
          for (const line of lineMap.values()) {
            const t = line.text.toUpperCase();
            if (t.includes('WHISTLING') && t.includes('SCIF')) {
              if (!match || line.y < match.y) {
                match = { x: line.targetX ?? line.fallbackX, y: line.y };
              }
            }
          }

          if (match) {
            const page = pages[i - 1];
            const { width, height } = page.getSize();
            console.log(`[export-pdf] Page ${i}: found WHISTLING SCIF at x=${match.x.toFixed(1)}, y=${match.y.toFixed(1)} (pageH=${height.toFixed(1)})`);
            if (match.y < height * 0.85) {
              const x = Math.min(Math.max(20, match.x + 10), width - targetWidthPt - 10);
              const y = Math.max(15, match.y - targetHeightPt - 4);
              page.drawImage(stampImg, {
                x,
                y,
                width: targetWidthPt,
                height: targetHeightPt,
              });
            }
          }
        }

        const stampedBytes = await pdfDoc.save();
        pdfBuf = Buffer.from(stampedBytes);
      } catch (e) {
        console.error('[export-pdf] pdfjs/pdf-lib stamp error:', e);
      }
    }

    return new NextResponse(pdfBuf, {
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
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
  }
}
