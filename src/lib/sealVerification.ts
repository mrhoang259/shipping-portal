import { supabase } from '@/lib/supabase';

/**
 * Boc tach tat ca ma seal hop le theo dinh dang WSV-XXXXX (5 ky tu chu/so)
 * Ho tro moi kieu nhap: "WSV-AAAAA / WSV-BBBBB", dau phay, dau cham, xuong dong...
 */
export function extractSealNumbers(rawInput: string | null | undefined): string[] {
  if (!rawInput) return [];
  const matches = String(rawInput).toUpperCase().match(/WSV-[A-Z0-9]{5}/g);
  if (!matches) return [];
  return Array.from(new Set(matches));
}

export interface SealCheckResult {
  ok: boolean;
  foundSeals: string[];
  invalidSeals: string[];
  alreadyUsedSeals: Array<{
    seal_number: string;
    truck_number: string | null;
    released_date: string | null;
    invoice_no: string | null;
  }>;
  message?: string;
}

/**
 * Kiem tra va (tuy chon) cap nhat trang thai Used + Truck number + Released date
 * Ho tro 1 xe dung nhieu seal trong cung 1 ngay (khong chan trung truck_number).
 */
/**
 * Tinh khoang cach Damerau-Levenshtein (bat ca loi go sai va dao vi tri 2 ky tu lien ke)
 */
function damerauLevenshtein(a: string, b: string): number {
  const m = a.length;
  const n = b.length;
  const dp: number[][] = Array.from({ length: m + 1 }, () => Array(n + 1).fill(0));
  for (let i = 0; i <= m; i++) dp[i][0] = i;
  for (let j = 0; j <= n; j++) dp[0][j] = j;
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(
        dp[i - 1][j] + 1,
        dp[i][j - 1] + 1,
        dp[i - 1][j - 1] + cost
      );
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) {
        dp[i][j] = Math.min(dp[i][j], dp[i - 2][j - 2] + 1);
      }
    }
  }
  return dp[m][n];
}

async function suggestSimilarSeals(invalidList: string[]): Promise<Record<string, string[]>> {
  const suggestions: Record<string, string[]> = {};
  if (invalidList.length === 0) return suggestions;

  const { data } = await supabase
    .from('seals')
    .select('seal_number, status')
    .order('status', { ascending: true }); // Uu tien In Stock truoc

  const allSeals = (data || []).map((r: any) => ({
    code: String(r.seal_number).toUpperCase(),
    inStock: r.status === 'In Stock',
  }));

  for (const inv of invalidList) {
    const invSuffix = inv.replace(/^WSV-/, '');
    const invSorted = invSuffix.split('').sort().join('');

    const scored = allSeals
      .map((item) => {
        const suf = item.code.replace(/^WSV-/, '');
        const isAnagram = suf === invSuffix || suf.split('').sort().join('') === invSorted;
        const dist = damerauLevenshtein(invSuffix, suf);
        return { ...item, isAnagram, dist };
      })
      .filter((x) => x.isAnagram || x.dist <= 2)
      .sort((a, b) => {
        if (a.isAnagram !== b.isAnagram) return a.isAnagram ? -1 : 1;
        if (a.dist !== b.dist) return a.dist - b.dist;
        if (a.inStock !== b.inStock) return a.inStock ? -1 : 1;
        return a.code.localeCompare(b.code);
      })
      .slice(0, 3)
      .map((x) => x.code + (x.inStock ? '' : ' (Used)'));

    if (scored.length > 0) {
      suggestions[inv] = scored;
    }
  }

  return suggestions;
}

export async function verifyAndConsumeSeals(params: {
  rawSealInput: string;
  truckNumber?: string | null;
  releasedDate?: string | null;
  invoiceNo?: string | null;
  sourceModule: 'load_plan' | 'eir' | 'delivery_note_asp';
  consume?: boolean;
}): Promise<SealCheckResult> {
  const foundSeals = extractSealNumbers(params.rawSealInput);
  if (foundSeals.length === 0) {
    return { ok: true, foundSeals: [], invalidSeals: [], alreadyUsedSeals: [] };
  }

  const { data, error } = await supabase
    .from('seals')
    .select('seal_number, status, truck_number, released_date, invoice_no')
    .in('seal_number', foundSeals);

  if (error) {
    return {
      ok: false,
      foundSeals,
      invalidSeals: [],
      alreadyUsedSeals: [],
      message: `Lỗi truy vấn bảng seals: ${error.message}`,
    };
  }

  const dbMap = new Map<string, any>();
  (data || []).forEach((row: any) => dbMap.set(String(row.seal_number).toUpperCase(), row));

  const invalidSeals: string[] = [];
  const alreadyUsedSeals: SealCheckResult['alreadyUsedSeals'] = [];

  for (const s of foundSeals) {
    const row = dbMap.get(s);
    if (!row) {
      invalidSeals.push(s);
    } else if (row.status === 'Transferred') {
      alreadyUsedSeals.push({
        seal_number: s,
        truck_number: row.remark || 'Đã chuyển cho Nhà máy 2',
        released_date: row.released_date || null,
        invoice_no: null,
      });
    } else if (row.status === 'Used') {
      const incomingInv = String(params.invoiceNo || '').trim();
      const existingInvs = String(row.invoice_no || '')
        .split(',')
        .map((x) => x.trim())
        .filter(Boolean);
      const sameInvoice = Boolean(incomingInv && existingInvs.includes(incomingInv));

      const sameTruck = Boolean(
        params.truckNumber &&
        row.truck_number &&
        String(row.truck_number).trim().toUpperCase() === String(params.truckNumber).trim().toUpperCase()
      );
      const sameDate = Boolean(
        params.releasedDate &&
        row.released_date &&
        String(row.released_date).slice(0, 10) === String(params.releasedDate).slice(0, 10)
      );

      // Cho phep 1 seal co nhieu invoice neu dong ghep cung xe & cung ngay
      if (!sameInvoice && !(sameTruck && (!row.released_date || !params.releasedDate || sameDate))) {
        alreadyUsedSeals.push({
          seal_number: s,
          truck_number: row.truck_number || null,
          released_date: row.released_date || null,
          invoice_no: row.invoice_no || null,
        });
      }
    }
  }

  if (invalidSeals.length > 0 || alreadyUsedSeals.length > 0) {
    const parts: string[] = [];
    if (invalidSeals.length > 0) {
      const sugMap = await suggestSimilarSeals(invalidSeals);
      const invalidDesc = invalidSeals
        .map((s) => {
          const sugs = sugMap[s];
          return sugs && sugs.length > 0
            ? `${s} (Gợi ý đúng: ${sugs.join(', ')})`
            : s;
        })
        .join('; ');
      parts.push(`Seal không có trong danh sách đã cấp: ${invalidDesc}`);
    }
    if (alreadyUsedSeals.length > 0) {
      const usedDesc = alreadyUsedSeals
        .map((u) => `${u.seal_number} (Xe: ${u.truck_number || '—'}, Ngày: ${u.released_date || '—'})`)
        .join('; ');
      parts.push(`Seal đã được sử dụng: ${usedDesc}`);
    }
    return {
      ok: false,
      foundSeals,
      invalidSeals,
      alreadyUsedSeals,
      message: parts.join(' | '),
    };
  }

  if (params.consume) {
    const releaseDateValue = params.releasedDate || new Date().toISOString().slice(0, 10);
    const incomingInv = String(params.invoiceNo || '').trim();
    for (const s of foundSeals) {
      const existing = dbMap.get(s);
      const existingInvs = String(existing?.invoice_no || '')
        .split(',')
        .map((x) => x.trim())
        .filter(Boolean);
      if (incomingInv && !existingInvs.includes(incomingInv)) {
        existingInvs.push(incomingInv);
      }
      const mergedInvoices = existingInvs.length > 0 ? existingInvs.join(', ') : null;

      await supabase
        .from('seals')
        .update({
          status: 'Used',
          truck_number: params.truckNumber || existing?.truck_number || null,
          released_date: releaseDateValue || existing?.released_date || null,
          source_module: params.sourceModule,
          invoice_no: mergedInvoices,
          updated_at: new Date().toISOString(),
        })
        .eq('seal_number', s);
    }
  }

  return { ok: true, foundSeals, invalidSeals: [], alreadyUsedSeals: [] };
}
