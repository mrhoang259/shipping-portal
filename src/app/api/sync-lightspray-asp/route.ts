import { NextResponse } from 'next/server';

const BASE_URL = 'https://wsvlightspray.vercel.app';
const PLANT_ID = '4a28c79f-412c-41a1-bd12-580ccd54cb48';
const ASP_DELIVERY_PARTY_ID = '353f67e0-cd42-4b5e-825f-2b9c1afba67e';

// Next.js Server Action IDs from LightSpray
const LOGIN_ACTION_ID = '60e791fdc3f6fafffbb9ce1a1af51e493d227fad0e';
const RECORD_ACTION_ID = '601d0abee0ba130dacdc823779106b9cb21cead250';

type LsCell = {
  sizeId: string;
  order?: number;
  aGrade?: number;
  shipped?: number;
  available?: number;
};

type LsPo = {
  id: string;
  wsvPoNo: string;
  cells?: LsCell[];
};

function parseCookies(res: Response): string {
  const anyHeaders = res.headers as unknown as { getSetCookie?: () => string[] };
  if (typeof anyHeaders.getSetCookie === 'function') {
    return anyHeaders.getSetCookie().map((c) => c.split(';')[0]).join('; ');
  }
  const single = res.headers.get('set-cookie');
  return single ? single.split(';')[0] : '';
}

function unescapeRscJson(html: string): string {
  return html.replace(/\\"/g, '"').replace(/\\\\/g, '\\');
}

function extractPoByNumber(html: string, poNumber: string): LsPo | null {
  const text = unescapeRscJson(html);
  const needle = `"wsvPoNo":"${poNumber}"`;
  const idx = text.indexOf(needle);
  if (idx === -1) return null;

  const start = text.lastIndexOf('{"id":"', idx);
  if (start === -1) return null;

  let depth = 0;
  let inString = false;
  let escape = false;
  for (let i = start; i < text.length; i++) {
    const ch = text[i];
    if (inString) {
      if (escape) {
        escape = false;
      } else if (ch === '\\') {
        escape = true;
      } else if (ch === '"') {
        inString = false;
      }
      continue;
    }
    if (ch === '"') {
      inString = true;
    } else if (ch === '{') {
      depth++;
    } else if (ch === '}') {
      depth--;
      if (depth === 0) {
        const raw = text.slice(start, i + 1);
        return JSON.parse(raw) as LsPo;
      }
    }
  }
  return null;
}

function normalizeDate(input: string): string {
  const s = (input || '').trim().slice(0, 10);
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) {
    return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  }
  return s;
}

export async function POST(req: Request) {
  try {
    const body = await req.json().catch(() => ({}));
    const rawPos: string[] = Array.isArray(body.pos)
      ? body.pos
      : Array.isArray(body.poNumbers)
        ? body.poNumbers
        : body.poNumber
          ? [String(body.poNumber)]
          : [];
    const poNumbers = rawPos.map((p) => String(p).trim()).filter(Boolean);
    const deliveryDate = normalizeDate(String(body.deliveryDate || body.shipDate || ''));
    const recipient = String(body.recipient || 'ASP').trim();
    const note = String(body.note || '').trim();
    const commit = Boolean(body.commit);

    if (poNumbers.length === 0 || !deliveryDate) {
      const msg = 'Thiếu số PO hoặc ngày giao hàng (deliveryDate).';
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 400 });
    }

    const user = process.env.LIGHTSPRAY_USER || '';
    const pass = process.env.LIGHTSPRAY_PASS || '';
    if (!user || !pass) {
      const msg = 'Thiếu biến môi trường LIGHTSPRAY_USER / LIGHTSPRAY_PASS trên server.';
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 500 });
    }

    // 1. Login to LightSpray via Next.js Server Action
    const loginFd = new FormData();
    loginFd.append('_1_employeeCode', user);
    loginFd.append('_1_pin', pass);
    loginFd.append('0', '[{},"$K1"]');

    const loginRes = await fetch(`${BASE_URL}/login`, {
      method: 'POST',
      headers: {
        accept: 'text/x-component',
        'next-action': LOGIN_ACTION_ID,
        origin: BASE_URL,
        referer: `${BASE_URL}/login`,
      },
      body: loginFd,
      redirect: 'manual',
    });

    const cookieHeader = parseCookies(loginRes);
    if (!cookieHeader || !cookieHeader.includes('auth-token')) {
      const msg = `Đăng nhập LightSpray thất bại (status ${loginRes.status}). Kiểm tra lại LIGHTSPRAY_USER / LIGHTSPRAY_PASS.`;
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 401 });
    }

    // 2. Fetch /shipments HTML (contains RSC JSON with poId/sizeId/available)
    const pageRes = await fetch(`${BASE_URL}/shipments`, {
      headers: { cookie: cookieHeader },
      cache: 'no-store',
    });
    if (!pageRes.ok) {
      const msg = `Không tải được trang /shipments (status ${pageRes.status}).`;
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 502 });
    }
    const html = await pageRes.text();

    // 3. Extract POs and build lines from available qty
    const lines: Array<{ poId: string; sizeId: string; qty: string }> = [];
    const missingPos: string[] = [];

    for (const poNo of poNumbers) {
      const po = extractPoByNumber(html, poNo);
      if (!po) {
        missingPos.push(poNo);
        continue;
      }
      for (const cell of po.cells || []) {
        const avail = Number(cell.available ?? 0);
        if (avail > 0) {
          lines.push({
            poId: po.id,
            sizeId: cell.sizeId,
            qty: String(avail),
          });
        }
      }
    }

    if (missingPos.length > 0) {
      const msg = `Không tìm thấy PO trên LightSpray: ${missingPos.join(', ')}`;
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 404 });
    }

    const totalPairs = lines.reduce((sum, l) => sum + Number(l.qty), 0);
    if (totalPairs === 0) {
      const msg = `PO ${poNumbers.join(', ')} không còn số lượng available (đã giao hết trên LightSpray).`;
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 400 });
    }

    // Dry run mode
    if (!commit) {
      const msg = `[DRY RUN] Sẵn sàng tạo upper delivery (${recipient}) cho ${poNumbers.join(', ')} (${totalPairs} prs, ngày ${deliveryDate}${note ? `, note: ${note}` : ''}).`;
      return NextResponse.json({
        ok: true,
        mode: 'dry-run',
        poNumbers,
        deliveryDate,
        recipient,
        totalPairs,
        linesCount: lines.length,
        message: msg,
        output: msg,
      });
    }

    // 4. Commit mode: call Record delivery Server Action
    const recordFd = new FormData();
    recordFd.append('_1_plantId', PLANT_ID);
    recordFd.append('_1_lines', JSON.stringify(lines));
    recordFd.append('_1_deliveryPartyId', ASP_DELIVERY_PARTY_ID);
    recordFd.append('_1_shippedOn', deliveryDate);
    recordFd.append('_1_note', note);
    recordFd.append('0', '[{},"$K1"]');

    const recordRes = await fetch(`${BASE_URL}/shipments`, {
      method: 'POST',
      headers: {
        accept: 'text/x-component',
        cookie: cookieHeader,
        'next-action': RECORD_ACTION_ID,
        origin: BASE_URL,
        referer: `${BASE_URL}/shipments`,
      },
      body: recordFd,
    });

    const recordText = await recordRes.text();
    if (!recordRes.ok) {
      const msg = `Gọi Record delivery (ASP) thất bại (status ${recordRes.status}): ${recordText.slice(0, 300)}`;
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 502 });
    }

    const msg = `DA BAM RECORD DELIVERY!\nPO: ${poNumbers.join(', ')}\nRecipient: ${recipient}\nTổng số lượng: ${totalPairs} prs\nDelivery date: ${deliveryDate}${note ? `\nNote: ${note}` : ''}\nASP đã lưu thành công trên LightSpray.`;
    return NextResponse.json({
      ok: true,
      mode: 'commit',
      poNumbers,
      deliveryDate,
      recipient,
      totalPairs,
      linesCount: lines.length,
      message: msg,
      output: msg,
    });
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ ok: false, error: message, output: message }, { status: 500 });
  }
}
