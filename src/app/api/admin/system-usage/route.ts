import { NextResponse } from 'next/server';
import { createClient } from '@supabase/supabase-js';

export const dynamic = 'force-dynamic';

const SUPABASE_FREE_DB_BYTES = 500 * 1024 * 1024; // 500 MB
const SUPABASE_FREE_STORAGE_BYTES = 1024 * 1024 * 1024; // 1 GB
const GITHUB_RECOMMENDED_REPO_BYTES = 1024 * 1024 * 1024; // 1 GB (khuyến nghị gói Free)
const VERCEL_FREE_DEPLOY_PER_DAY = 100;

export async function GET() {
  const supabaseUrl = process.env.NEXT_PUBLIC_SUPABASE_URL || '';
  const supabaseKey =
    process.env.SUPABASE_SERVICE_ROLE_KEY || process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY || '';

  const result: Record<string, unknown> = {
    checkedAt: new Date().toISOString(),
    supabase: { ok: false },
    github: { ok: false },
    vercel: { ok: false },
  };

  // 1. SUPABASE
  try {
    if (!supabaseUrl || !supabaseKey) throw new Error('Thiếu cấu hình Supabase env');
    const sb = createClient(supabaseUrl, supabaseKey);
    const { data, error } = await sb.rpc('get_admin_system_stats');
    if (error) throw error;

    const dbBytes = Number(data?.db_size_bytes || 0);
    const storageBytes = Number(data?.storage_size_bytes || 0);
    result.supabase = {
      ok: true,
      dbUsedBytes: dbBytes,
      dbLimitBytes: SUPABASE_FREE_DB_BYTES,
      dbPct: Math.min(100, Number(((dbBytes / SUPABASE_FREE_DB_BYTES) * 100).toFixed(2))),
      storageUsedBytes: storageBytes,
      storageLimitBytes: SUPABASE_FREE_STORAGE_BYTES,
      storagePct: Math.min(100, Number(((storageBytes / SUPABASE_FREE_STORAGE_BYTES) * 100).toFixed(2))),
      tables: Array.isArray(data?.tables) ? data.tables : [],
    };
  } catch (e: unknown) {
    result.supabase = { ok: false, error: e instanceof Error ? e.message : String(e) };
  }

  // 2. GITHUB
  try {
    const repo = process.env.GITHUB_REPO || 'mrhoang259/shipping-portal';
    const headers: Record<string, string> = {
      Accept: 'application/vnd.github+json',
      'User-Agent': 'shipping-portal-admin',
    };
    if (process.env.GITHUB_TOKEN) {
      headers.Authorization = `Bearer ${process.env.GITHUB_TOKEN}`;
    }

    const res = await fetch(`https://api.github.com/repos/${repo}`, {
      headers,
      cache: 'no-store',
    });
    if (!res.ok) throw new Error(`GitHub API ${res.status}`);
    const gh = await res.json();
    const repoBytes = Number(gh.size || 0) * 1024;
    const rateRemaining = Number(res.headers.get('x-ratelimit-remaining') || 0);
    const rateLimit = Number(res.headers.get('x-ratelimit-limit') || 60);

    result.github = {
      ok: true,
      repo: gh.full_name,
      isPrivate: Boolean(gh.private),
      repoUsedBytes: repoBytes,
      repoLimitBytes: GITHUB_RECOMMENDED_REPO_BYTES,
      repoPct: Math.min(100, Number(((repoBytes / GITHUB_RECOMMENDED_REPO_BYTES) * 100).toFixed(2))),
      defaultBranch: gh.default_branch,
      pushedAt: gh.pushed_at,
      rateRemaining,
      rateLimit,
    };
  } catch (e: unknown) {
    result.github = {
      ok: false,
      error:
        e instanceof Error
          ? e.message
          : 'Không lấy được dữ liệu GitHub (nếu repo private, thêm GITHUB_TOKEN vào .env.local / Vercel)',
    };
  }

  // 3. VERCEL
  try {
    const vercelToken = process.env.VERCEL_TOKEN;
    if (!vercelToken) {
      throw new Error('Chưa cấu hình VERCEL_TOKEN trong .env.local / Vercel Env');
    }
    const projectId = process.env.VERCEL_PROJECT_ID || '';
    const q = projectId ? `?projectId=${encodeURIComponent(projectId)}&limit=100` : '?limit=100';
    const res = await fetch(`https://api.vercel.com/v6/deployments${q}`, {
      headers: { Authorization: `Bearer ${vercelToken}` },
      cache: 'no-store',
    });
    if (!res.ok) throw new Error(`Vercel API ${res.status}`);
    const vData = await res.json();
    const deployments: Array<{ created?: number; state?: string; url?: string }> =
      Array.isArray(vData.deployments) ? vData.deployments : [];

    const nowMs = Date.now();
    const last24hCount = deployments.filter(
      (d) => typeof d.created === 'number' && nowMs - d.created <= 24 * 60 * 60 * 1000
    ).length;
    const latest = deployments[0] || null;

    result.vercel = {
      ok: true,
      deploymentsLast24h: last24hCount,
      deployLimitPerDay: VERCEL_FREE_DEPLOY_PER_DAY,
      deployPct: Math.min(100, Number(((last24hCount / VERCEL_FREE_DEPLOY_PER_DAY) * 100).toFixed(2))),
      totalFetched: deployments.length,
      latestState: latest?.state || 'UNKNOWN',
      latestUrl: latest?.url || '',
      latestCreatedAt: latest?.created ? new Date(latest.created).toISOString() : null,
      bandwidthLimitGb: 100,
    };
  } catch (e: unknown) {
    result.vercel = { ok: false, error: e instanceof Error ? e.message : String(e) };
  }

  return NextResponse.json(result);
}
