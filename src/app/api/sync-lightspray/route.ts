import { NextResponse } from 'next/server';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import path from 'node:path';

const execFileAsync = promisify(execFile);

export async function POST(req: Request) {
  try {
    const body = await req.json();
    const pos: string[] = Array.isArray(body.pos)
      ? body.pos.map((x: unknown) => String(x || '').trim()).filter(Boolean)
      : [];
    const shipDate = String(body.shipDate || '').trim().slice(0, 10);
    const bookingNo = String(body.bookingNo || '').trim();
    const commit = Boolean(body.commit);

    if (pos.length === 0) {
      return NextResponse.json({ ok: false, error: 'Chưa chọn PO nào.' }, { status: 400 });
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(shipDate)) {
      return NextResponse.json({ ok: false, error: `Ngày Exit Factory không hợp lệ: "${shipDate}"` }, { status: 400 });
    }

    const scriptPath = path.resolve(process.cwd(), 'scripts/sync-lightspray.mjs');
    const args = [scriptPath, pos.join(','), shipDate, bookingNo];
    if (commit) args.push('--commit');

    const { stdout, stderr } = await execFileAsync('node', args, {
      cwd: process.cwd(),
      timeout: 180000,
    });

    return NextResponse.json({ ok: true, output: stdout, stderr });
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ ok: false, error: message }, { status: 500 });
  }
}
