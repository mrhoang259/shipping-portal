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
export const maxDuration = 60;

async function convertBatchXlsxViaExcelCom(
  items: { buf: Buffer; outName: string }[]
): Promise<{ pdfBuf: Buffer; outName: string }[]> {
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'exp-pdf-batch-'));
  try {
    const pairs: { xlsxPath: string; pdfPath: string; outName: string }[] = [];
    for (let i = 0; i < items.length; i++) {
      const xlsxPath = path.join(tmpDir, `input_${i}.xlsx`);
      const pdfPath = path.join(tmpDir, `output_${i}.pdf`);
      await fs.writeFile(xlsxPath, items[i].buf);
      pairs.push({ xlsxPath, pdfPath, outName: items[i].outName });
    }

    const psWork = pairs
      .map((pair) => {
        const escX = pair.xlsxPath.replace(/'/g, "''");
        const escP = pair.pdfPath.replace(/'/g, "''");
        return [
          `$wb = $excel.Workbooks.Open('${escX}', 0, $true)`,
          "foreach ($ws in $wb.Worksheets) { try { $ws.PageSetup.PaperSize = 9 } catch {} }",
          `$wb.ExportAsFixedFormat(0, '${escP}', 0, $true, $false)`,
          "$wb.Close($false)",
        ].join('; ');
      })
      .join('; ');

    const psLines = [
      "$ErrorActionPreference = 'Stop'",
      "$excel = New-Object -ComObject Excel.Application",
      "$excel.Visible = $false",
      "$excel.DisplayAlerts = $false",
      "$excel.ScreenUpdating = $false",
      "$excel.EnableEvents = $false",
      "try {",
      "  try { $excel.Calculation = -4135 } catch {}",
      psWork,
      "} finally {",
      "  try { $excel.Calculation = -4105 } catch {}",
      "  $excel.Quit()",
      "  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null",
      "}",
    ];

    await execFileAsync('powershell.exe', [
      '-NoProfile',
      '-NonInteractive',
      '-Command',
      psLines.join('; '),
    ]);

    const results: { pdfBuf: Buffer; outName: string }[] = [];
    for (const pair of pairs) {
      const pdfBuf = await fs.readFile(pair.pdfPath);
      results.push({ pdfBuf, outName: pair.outName });
    }
    return results;
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
  }
}

async function applyStampToPdf(pdfBuf: Buffer, stampBytes: Buffer): Promise<Buffer> {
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
  });
  const pdfjsDoc = await loadingTask.promise;

  const pdfDoc = await PDFDocument.load(pdfBuf);
  const stampImg = await pdfDoc.embedPng(stampBytes);

  const baseWidthPt = 180;
  const baseHeightPt = baseWidthPt * (stampImg.height / stampImg.width);
  const targetWidthPt = baseWidthPt - 1.5;
  const targetHeightPt = baseHeightPt - 2;
  const pages = pdfDoc.getPages();

  for (let i = 1; i <= pdfjsDoc.numPages; i++) {
    const jsPage = await pdfjsDoc.getPage(i);
    const content = await jsPage.getTextContent();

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
      if (match.y < height * 0.85) {
        const x = Math.min(Math.max(20, match.x + 5), width - targetWidthPt - 15);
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
  return Buffer.from(stampedBytes);
}


async function convertBatchXlsxViaGotenberg(
  items: { buf: Buffer; outName: string }[]
): Promise<{ pdfBuf: Buffer; outName: string }[]> {
  const baseUrl = (process.env.GOTENBERG_URL || '').replace(/\/+$/, '');
  if (!baseUrl) {
    throw new Error('Missing GOTENBERG_URL');
  }

  const convertOne = async (item: { buf: Buffer; outName: string }, i: number) => {
    const fd = new FormData();
    const blob = new Blob([new Uint8Array(item.buf)], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const inName = item.outName.replace(/\.pdf$/i, '.xlsx') || `input_${i}.xlsx`;
    fd.append('files', blob, inName);

    let res: Response | null = null;
    for (let attempt = 0; attempt < 3; attempt++) {
      res = await fetch(`${baseUrl}/forms/libreoffice/convert`, {
        method: 'POST',
        body: fd,
      });
      if (res.ok) break;
      if ((res.status === 502 || res.status === 503 || res.status === 504) && attempt < 2) {
        await new Promise((r) => setTimeout(r, 2500 + attempt * 2000));
        continue;
      }
      break;
    }

    if (!res || !res.ok) {
      const status = res?.status || 503;
      const errText = res ? await res.text().catch(() => '') : '';
      if (status === 502 || status === 503 || status === 504) {
        const wakingErr: any = new Error(
          'Máy chủ tạo PDF đang khởi động lại sau thời gian chờ. Vui lòng thử lại sau vài giây.'
        );
        wakingErr.code = 'PDF_SERVICE_WAKING';
        wakingErr.status = 503;
        throw wakingErr;
      }
      throw new Error(`Gotenberg convert failed (${status}): ${errText}`);
    }

    const pdfBuf = Buffer.from(await res.arrayBuffer());
    return { pdfBuf, outName: item.outName };
  };

  // Chạy song song tối đa 3 file mỗi đợt để nhanh hơn mà vẫn an toàn RAM trên Render Free
  const CONCURRENCY = 2;
  const results: { pdfBuf: Buffer; outName: string }[] = [];
  for (let i = 0; i < items.length; i += CONCURRENCY) {
    const chunk = items.slice(i, i + CONCURRENCY);
    const chunkResults = await Promise.all(chunk.map((item, idx) => convertOne(item, i + idx)));
    results.push(...chunkResults);
  }
  return results;
}

async function convertBatchXlsxSmart(
  items: { buf: Buffer; outName: string }[]
): Promise<{ pdfBuf: Buffer; outName: string }[]> {
  if (process.env.GOTENBERG_URL && process.env.GOTENBERG_URL.trim()) {
    return convertBatchXlsxViaGotenberg(items);
  }
  return convertBatchXlsxViaExcelCom(items);
}

export async function POST(req: NextRequest) {
  try {
    const form = await req.formData();
    const withSignature = String(form.get('withSignature') || '0') === '1';

    let stampBytes: Buffer | null = null;
    if (withSignature) {
      try {
        const stampPath = path.join(process.cwd(), 'public', 'stamp.png');
        stampBytes = await fs.readFile(stampPath);
      } catch {
        stampBytes = null;
      }
    }

    // Chế độ BATCH: nhận nhiều file qua key 'files'
    const batchFiles = form.getAll('files').filter((f): f is File => f instanceof File);
    if (batchFiles.length > 0) {
      const items = await Promise.all(
        batchFiles.map(async (f) => ({
          buf: Buffer.from(await f.arrayBuffer()),
          outName: (f.name || 'document.xlsx').replace(/\.xlsx$/i, '') + '.pdf',
        }))
      );

      const converted = await convertBatchXlsxSmart(items);
      const outFiles = [];
      for (const item of converted) {
        let finalBuf = item.pdfBuf;
        if (stampBytes) {
          try {
            finalBuf = await applyStampToPdf(finalBuf, stampBytes);
          } catch (e) {
            console.error('[export-pdf] batch stamp error:', item.outName, e);
          }
        }
        outFiles.push({
          filename: item.outName,
          base64: finalBuf.toString('base64'),
        });
      }
      return NextResponse.json({ files: outFiles });
    }

    // Chế độ đơn lẻ: giữ nguyên tương thích cũ
    const file = form.get('file') as File | null;
    if (!file) {
      return NextResponse.json({ error: 'Missing file' }, { status: 400 });
    }
    const rawName = (file.name || 'document.xlsx').replace(/\.xlsx$/i, '') + '.pdf';
    const buf = Buffer.from(await file.arrayBuffer());

    const [converted] = await convertBatchXlsxSmart([{ buf, outName: rawName }]);
    let pdfBuf = converted.pdfBuf;

    if (stampBytes) {
      try {
        pdfBuf = await applyStampToPdf(pdfBuf, stampBytes);
      } catch (e) {
        console.error('[export-pdf] pdfjs/pdf-lib stamp error:', e);
      }
    }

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
