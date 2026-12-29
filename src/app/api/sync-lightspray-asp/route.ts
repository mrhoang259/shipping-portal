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
    const deliveryDate = String(body.deliveryDate || '').trim().slice(0, 10);
    const recipient = String(body.recipient || 'ASP').trim();
    const note = String(body.note || '').trim();
    const commit = Boolean(body.commit);

    if (pos.length === 0) {
      return NextResponse.json({ ok: false, error: 'Chưa chọn PO ASP nào.' }, { status: 400 });
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(deliveryDate)) {
      return NextResponse.json({ ok: false, error: `Ngày giao hàng không hợp lệ: "${deliveryDate}"` }, { status: 400 });
    }

    const scriptPath = path.resolve(process.cwd(), 'scripts/sync-lightspray-asp.mjs');
    const args = [scriptPath, pos.join(','), deliveryDate, recipient, note];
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
