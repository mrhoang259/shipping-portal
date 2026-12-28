import { NextRequest, NextResponse } from 'next/server';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';

const execFileAsync = promisify(execFile);

export async function POST(req: NextRequest) {
  let tmpDir = '';
  try {
    const form = await req.formData();
    const file = form.get('file') as File | null;
    const withSignature = String(form.get('withSignature') || '0') === '1';
    if (!file) {
      return NextResponse.json({ error: 'Missing xlsx file' }, { status: 400 });
    }

    tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'inv-pdf-'));
    const safeBase = (file.name || 'shipping-doc.xlsx').replace(/[^\w.-]+/g, '_');
    const xlsxName = safeBase.endsWith('.xlsx') ? safeBase : `${safeBase}.xlsx`;
    const xlsxPath = path.join(tmpDir, xlsxName);
    const pdfName = xlsxName.replace(/\.xlsx$/i, '.pdf');
    const pdfPath = path.join(tmpDir, pdfName);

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
    const escStamp = stampPath.replace(/'/g, "''");

    const psLines = [
      "$ErrorActionPreference = 'Stop'",
      "$excel = New-Object -ComObject Excel.Application",
      "$excel.Visible = $false",
      "$excel.DisplayAlerts = $false",
      "try {",
      `  $wb = $excel.Workbooks.Open('${escXlsx}')`,
    ];

    if (hasStamp) {
      psLines.push(
        "  foreach ($ws in $wb.Worksheets) {",
        "    $found = $ws.Cells.Find('WHISTLING SCIF', $ws.Cells.Item(1,1), -4163, 2, 1, 2, $false)",
        "    if ($null -ne $found) {",
        "      $left = [double]$found.Left + 10",
        `      $pic = $ws.Shapes.AddPicture('${escStamp}', 0, -1, $left, 0, -1, -1)`,
        "      $pic.LockAspectRatio = -1",
        "      $pic.Width = 110",
        "      $pic.Placement = 3",
        "      $pic.Top = [double]$found.Top + [double]$found.Height + 2",
        "      $pic.ZOrder(1) | Out-Null",
        "      $pa = $ws.PageSetup.PrintArea",
        "      if ($pa) {",
        "        $paRange = $ws.Range($pa)",
        "        $lastPaRow = $paRange.Row + $paRange.Rows.Count - 1",
        "        $picBottom = [double]$pic.Top + [double]$pic.Height",
        "        while (([double]$ws.Cells.Item($lastPaRow + 1, 1).Top) -lt ($picBottom + 6) -and $lastPaRow -lt 200) {",
        "          $lastPaRow++",
        "        }",
        "        $firstCol = $paRange.Column",
        "        $lastCol = $firstCol + $paRange.Columns.Count - 1",
        "        $ws.PageSetup.PrintArea = $ws.Range($ws.Cells.Item($paRange.Row, $firstCol), $ws.Cells.Item($lastPaRow, $lastCol)).Address()",
        "      }",
        "    }",
        "  }"
      );
    }

    psLines.push(
      `  $wb.ExportAsFixedFormat(0, '${escPdf}')`,
      "  $wb.Close($false)",
      "} finally {",
      "  $excel.Quit()",
      "  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null",
      "}"
    );

    await execFileAsync('powershell.exe', [
      '-NoProfile',
      '-NonInteractive',
      '-Command',
      psLines.join('; '),
    ]);

    const pdfBuf = await fs.readFile(pdfPath);

    return new NextResponse(pdfBuf, {
      status: 200,
      headers: {
        'Content-Type': 'application/pdf',
        'Content-Disposition': `attachment; filename="${pdfName}"`,
      },
    });
  } catch (err: any) {
    console.error('export-pdf error:', err);
    return NextResponse.json(
      { error: err?.message || 'Failed to convert Excel to PDF via Excel COM' },
      { status: 500 }
    );
  } finally {
    if (tmpDir) {
      await fs.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
    }
  }
}
