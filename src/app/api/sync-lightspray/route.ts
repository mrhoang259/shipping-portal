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

type IncomingGroup = {
  invoiceNo?: string;
  bookingNo?: string;
  bookingRef?: string;
  shipDate?: string;
  pos?: string[];
  poNumbers?: string[];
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
  const s = (input || '').trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) {
    return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  }
  return s;
}

export async function POST(req: Request) {
  try {
    const body = await req.json().catch(() => ({}));
    const defaultShipDate = normalizeDate(String(body.shipDate || ''));
    const defaultBookingNo = String(body.bookingNo || body.bookingRef || '').trim();
    const commit = Boolean(body.commit);

    // Normalize input into an array of groups (each group = 1 MES delivery)
    const rawGroups: Array<{ invoiceNo: string; bookingNo: string; shipDate: string; poNumbers: string[] }> = [];

    if (Array.isArray(body.groups) && body.groups.length > 0) {
      for (const g of body.groups as IncomingGroup[]) {
        const pos = Array.isArray(g.pos)
          ? g.pos
          : Array.isArray(g.poNumbers)
            ? g.poNumbers
            : [];
        const poNumbers = Array.from(new Set(pos.map((p) => String(p).trim()).filter(Boolean)));
        if (poNumbers.length === 0) continue;
        rawGroups.push({
          invoiceNo: String(g.invoiceNo || '').trim(),
          bookingNo: String(g.bookingNo || g.bookingRef || defaultBookingNo).trim(),
          shipDate: normalizeDate(String(g.shipDate || defaultShipDate)),
          poNumbers,
        });
      }
    } else {
      // Fallback: single-group legacy format
      const rawPos: string[] = Array.isArray(body.pos)
        ? body.pos
        : Array.isArray(body.poNumbers)
          ? body.poNumbers
          : body.poNumber
            ? [String(body.poNumber)]
            : [];
      const poNumbers = Array.from(new Set(rawPos.map((p) => String(p).trim()).filter(Boolean)));
      if (poNumbers.length > 0) {
        rawGroups.push({
          invoiceNo: String(body.invoiceNo || '').trim(),
          bookingNo: defaultBookingNo,
          shipDate: defaultShipDate,
          poNumbers,
        });
      }
    }

    if (rawGroups.length === 0 || rawGroups.some((g) => !g.shipDate)) {
      const msg = 'Thiếu số PO hoặc Ship date (Exit Factory).';
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 400 });
    }

    const user = process.env.LIGHTSPRAY_USER || '';
    const pass = process.env.LIGHTSPRAY_PASS || '';
    if (!user || !pass) {
      const msg = 'Thiếu biến môi trường LIGHTSPRAY_USER / LIGHTSPRAY_PASS trên server.';
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 500 });
    }

    // 1. Login once for the whole batch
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

    // 2. Fetch /shipments HTML once
    const pageRes = await fetch(`${BASE_URL}/shipments`, {
      headers: { cookie: cookieHeader },
      cache: 'no-store',
    });
    if (!pageRes.ok) {
      const msg = `Không tải được trang /shipments (status ${pageRes.status}).`;
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 502 });
    }
    const html = await pageRes.text();

    // 3. Prepare lines for each group
    const prepared: Array<{
      label: string;
      invoiceNo: string;
      bookingNo: string;
      shipDate: string;
      poNumbers: string[];
      lines: Array<{ poId: string; sizeId: string; qty: string }>;
      totalPairs: number;
      primary: LsPo;
    }> = [];
    const missingPos: string[] = [];
    const emptyGroups: string[] = [];

    for (const g of rawGroups) {
      const label = g.invoiceNo || g.bookingNo || g.poNumbers.join(', ');
      const foundPos: LsPo[] = [];
      const lines: Array<{ poId: string; sizeId: string; qty: string }> = [];

      for (const poNo of g.poNumbers) {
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

      const totalPairs = lines.reduce((sum, l) => sum + Number(l.qty), 0);
      if (totalPairs === 0) {
        emptyGroups.push(label);
        continue;
      }

      prepared.push({
        label,
        invoiceNo: g.invoiceNo,
        bookingNo: g.bookingNo,
        shipDate: g.shipDate,
        poNumbers: foundPos.map((p) => p.wsvPoNo),
        lines,
        totalPairs,
        primary: foundPos[0],
      });
    }

    if (missingPos.length > 0) {
      const msg = `Không tìm thấy PO trên LightSpray: ${missingPos.join(', ')}`;
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 404 });
    }

    if (prepared.length === 0) {
      const msg = `Không còn số lượng available để tạo shipment trên LightSpray (${emptyGroups.join(', ')}).`;
      return NextResponse.json({ ok: false, error: msg, output: msg }, { status: 400 });
    }

    const grandTotalPairs = prepared.reduce((sum, g) => sum + g.totalPairs, 0);

    // Dry run mode
    if (!commit) {
      const detailLines = prepared.map(
        (g) => `- ${g.label}: ${g.poNumbers.join(', ')} (${g.totalPairs} prs, ngày ${g.shipDate}${g.bookingNo ? `, booking ${g.bookingNo}` : ''})`
      );
      const msg = `[DRY RUN] Sẵn sàng tạo ${prepared.length} phiếu shipment:\n${detailLines.join('\n')}\nTổng: ${grandTotalPairs} prs`;
      return NextResponse.json({
        ok: true,
        mode: 'dry-run',
        totalPairs: grandTotalPairs,
        groupsCount: prepared.length,
        message: msg,
        output: msg,
      });
    }

    // 4. Commit mode: 1 Record request per Invoice/Booking group
    const results: Array<{ label: string; poNumbers: string[]; totalPairs: number; ok: boolean; error?: string }> = [];

    for (const g of prepared) {
      const recordFd = new FormData();
      recordFd.append('_1_plantId', PLANT_ID);
      recordFd.append('_1_lines', JSON.stringify(g.lines));
      recordFd.append('_1_aqlNote', '');
      recordFd.append('_1_shippedOn', g.shipDate);
      recordFd.append('_1_bookingRef', g.bookingNo);
      recordFd.append('_1_country', g.primary.country || '');
      recordFd.append('_1_warehouse', g.primary.warehouse || '');
      recordFd.append('_1_mos', g.primary.mos || '');
      recordFd.append('_1_note', g.invoiceNo ? `INV: ${g.invoiceNo}` : '');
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
        results.push({
          label: g.label,
          poNumbers: g.poNumbers,
          totalPairs: g.totalPairs,
          ok: false,
          error: `HTTP ${recordRes.status}: ${recordText.slice(0, 150)}`,
        });
      } else {
        results.push({
          label: g.label,
          poNumbers: g.poNumbers,
          totalPairs: g.totalPairs,
          ok: true,
        });
      }
    }

    const succeeded = results.filter((r) => r.ok);
    const failed = results.filter((r) => !r.ok);
    const okTotalPairs = succeeded.reduce((sum, r) => sum + r.totalPairs, 0);

    const logLines: string[] = [];
    if (succeeded.length > 0) {
      logLines.push('DA BAM RECORD!');
    }
    for (const r of succeeded) {
      logLines.push(`OK - ${r.label}: ${r.poNumbers.join(', ')} (${r.totalPairs} prs)`);
    }
    for (const r of failed) {
      logLines.push(`LOI - ${r.label}: ${r.error}`);
    }
    if (emptyGroups.length > 0) {
      logLines.push(`BO QUA (hết available): ${emptyGroups.join(', ')}`);
    }
    logLines.push(`Tổng đã ghi nhận: ${okTotalPairs} prs (${succeeded.length}/${results.length} phiếu)`);

    const msg = logLines.join('\n');
    const allFailed = succeeded.length === 0;

    return NextResponse.json(
      {
        ok: !allFailed,
        mode: 'commit',
        poNumbers: succeeded.flatMap((r) => r.poNumbers),
        totalPairs: okTotalPairs,
        groupsCount: succeeded.length,
        message: msg,
        output: msg,
        ...(allFailed ? { error: msg } : {}),
      },
      { status: allFailed ? 502 : 200 }
    );
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ ok: false, error: message, output: message }, { status: 500 });
  }
}
