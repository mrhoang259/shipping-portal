import { NextResponse } from 'next/server';

const BASE_URL = 'https://wsvlightspray.vercel.app';
const PLANT_ID = '4a28c79f-412c-41a1-bd12-580ccd54cb48';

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
  country?: string;
  warehouse?: string;
  mos?: string;
  aql?: { kind?: string; on?: string } | null;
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

  // Walk backwards to find the opening '{' of this PO object
  const start = text.lastIndexOf('{"id":"', idx);
  if (start === -1) return null;

  // Walk forward tracking brace depth to get the exact JSON object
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
  const s = (input || '').trim();
  // Convert dd/mm/yyyy -> yyyy-mm-dd if needed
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
    const shipDate = normalizeDate(String(body.shipDate || ''));
    const bookingNo = String(body.bookingNo || body.bookingRef || '').trim();
    const commit = Boolean(body.commit);

    if (poNumbers.length === 0 || !shipDate) {
      return NextResponse.json({ ok: false, error: 'Thiếu số PO hoặc Ship date (Exit Factory).', output: String('Thiếu số PO hoặc Ship date (Exit Factory).') }, { status: 400 });
    }

    const user = process.env.LIGHTSPRAY_USER || '';
    const pass = process.env.LIGHTSPRAY_PASS || '';
    if (!user || !pass) {
      return NextResponse.json({ ok: false, error: 'Thiếu biến môi trường LIGHTSPRAY_USER / LIGHTSPRAY_PASS trên server.',, output: String('Thiếu biến môi trường LIGHTSPRAY_USER / LIGHTSPRAY_PASS trên server.',) }, { status: 500 });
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
      return NextResponse.json(
        {
          ok: false,
          error: `Đăng nhập LightSpray thất bại (status ${loginRes.status}). Kiểm tra lại LIGHTSPRAY_USER / LIGHTSPRAY_PASS.`,
        },
        { status: 401 }
      );
    }

    // 2. Fetch /shipments HTML (contains RSC JSON with poId/sizeId/available)
    const pageRes = await fetch(`${BASE_URL}/shipments`, {
      headers: { cookie: cookieHeader },
      cache: 'no-store',
    });
    if (!pageRes.ok) {
      return NextResponse.json(
        { ok: false, error: `Không tải được trang /shipments (status ${pageRes.status}).` },
        { status: 502 }
      );
    }
    const html = await pageRes.text();

    // 3. Extract POs and build lines from available qty
    const foundPos: LsPo[] = [];
    const lines: Array<{ poId: string; sizeId: string; qty: string }> = [];
    const missingPos: string[] = [];

    for (const poNo of poNumbers) {
      const po = extractPoByNumber(html, poNo);
      if (!po) {
        missingPos.push(poNo);
        continue;
      }
      foundPos.push(po);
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
      return NextResponse.json(
        {
          ok: false,
          error: `Không tìm thấy PO trên LightSpray: ${missingPos.join(', ')}`,
        },
        { status: 404 }
      );
    }

    const totalPairs = lines.reduce((sum, l) => sum + Number(l.qty), 0);
    const primary = foundPos[0];

    if (totalPairs === 0) {
      return NextResponse.json(
        {
          ok: false,
          error: `PO ${poNumbers.join(', ')} không còn số lượng available (đã ship hết trên LightSpray).`,
        },
        { status: 400 }
      );
    }

    // Dry run mode: return preview without recording
    if (!commit) {
      const msg = `[DRY RUN] Sẵn sàng tạo shipment cho ${poNumbers.join(', ')} (${totalPairs} prs, ngày ${shipDate}${bookingNo ? `, booking ${bookingNo}` : ''}).`;
      return NextResponse.json({
        ok: true,
        mode: 'dry-run',
        poNumbers,
        shipDate,
        bookingNo,
        totalPairs,
        linesCount: lines.length,
        country: primary.country || '',
        warehouse: primary.warehouse || '',
        mos: primary.mos || '',
        message: msg,
        output: msg,
      });
    }

    // 4. Commit mode: call Record Server Action
    const recordFd = new FormData();
    recordFd.append('_1_plantId', PLANT_ID);
    recordFd.append('_1_lines', JSON.stringify(lines));
    recordFd.append('_1_aqlNote', '');
    recordFd.append('_1_shippedOn', shipDate);
    recordFd.append('_1_bookingRef', bookingNo);
    recordFd.append('_1_country', primary.country || '');
    recordFd.append('_1_warehouse', primary.warehouse || '');
    recordFd.append('_1_mos', primary.mos || '');
    recordFd.append('_1_note', '');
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
      return NextResponse.json(
        {
          ok: false,
          error: `Gọi Record LightSpray thất bại (status ${recordRes.status}): ${recordText.slice(0, 300)}`,
        },
        { status: 502 }
      );
    }

    const msg = `DA BAM RECORD!\nPO: ${poNumbers.join(', ')}\nTổng số lượng: ${totalPairs} prs\nShip date: ${shipDate}${bookingNo ? `\nBooking: ${bookingNo}` : ''}\nĐã đồng bộ thành công sang LightSpray.`;
    return NextResponse.json({
      ok: true,
      mode: 'commit',
      poNumbers,
      shipDate,
      bookingNo,
      totalPairs,
      linesCount: lines.length,
      message: msg,
      output: msg,
    });
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ ok: false, error: message, output: String(message) }, { status: 500 });
  }
}
