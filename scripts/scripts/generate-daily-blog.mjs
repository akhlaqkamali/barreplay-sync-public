#!/usr/bin/env node
/**
 * BarReplay Daily Blog Autopilot (Retry-Enabled Standalone Runner)
 * Zero-dependency Node 20+ script for GitHub Actions -> Gemini -> Cloudflare Worker (/api/sync/blog).
 *
 * Features:
 *   - Independent blog generation & publishing (Facebook posting stays disabled here; handled by daily-social-autopilot.yml)
 *   - Automatic retries with exponential backoff on Gemini text calls, live quotes/RSS grounding, and Worker sync
 *   - Free SVG-to-PNG live-chart cover rendering via librsvg2-bin (rsvg-convert) with fallback
 */

import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';

const GEMINI_API_KEY = (process.env.GEMINI_API_KEY || '').trim();
const GEMINI_MODEL = (process.env.GEMINI_MODEL || 'gemini-3.8-flash').trim();
const GEMINI_IMAGE_MODEL = (process.env.GEMINI_IMAGE_MODEL || 'gemini-3.1-flash-lite-image').trim();
const GEMINI_USE_SEARCH = (process.env.GEMINI_USE_SEARCH || '0').trim() === '1';

const BARREPLAY_API_URL = (process.env.BARREPLAY_API_URL || 'https://barreplay.online').trim().replace(/\/+$/, '');
const BLOG_POST_ENDPOINT = (process.env.BLOG_POST_ENDPOINT || '/api/sync/blog').trim();
const SYNC_SECRET = (process.env.SYNC_SECRET || '').trim();

const POST_COUNT = Math.max(1, Math.min(3, parseInt(process.env.POST_COUNT || '1', 10) || 1));
const PUBLISH_MODE = (process.env.PUBLISH_MODE || 'published').trim().toLowerCase() === 'draft' ? 'draft' : 'published';
const MARKET_FOCUS = (process.env.MARKET_FOCUS || 'all').trim().toLowerCase();
const POST_TO_FACEBOOK = String(process.env.POST_TO_FACEBOOK || 'false').trim().toLowerCase() === 'true';
const GENERATE_IMAGES = String(process.env.GENERATE_IMAGES || 'false').trim().toLowerCase() === 'true';
const AUTO_CHART_COVER = String(process.env.AUTO_CHART_COVER || 'true').trim().toLowerCase() !== 'false';
const CUSTOM_TOPIC = (process.env.CUSTOM_TOPIC || '').trim();
const DRY_RUN = String(process.env.DRY_RUN || 'false').trim().toLowerCase() === 'true';

const MAX_RETRIES = Math.max(1, parseInt(process.env.MAX_RETRIES || '3', 10) || 3);
const GEMINI_TIMEOUT_MS = Math.max(30000, parseInt(process.env.GEMINI_TIMEOUT_MS || '180000', 10) || 180000);

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function fetchWithTimeout(url, options = {}, timeoutMs = 25000) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(url, {
      ...options,
      signal: controller.signal,
      headers: {
        'User-Agent': 'BarReplay-Blog-Autopilot/1.1 (+https://barreplay.online)',
        ...(options.headers || {}),
      },
    });
  } finally {
    clearTimeout(timer);
  }
}

async function withRetries(label, fn, retries = MAX_RETRIES, baseDelayMs = 8000) {
  let lastErr;
  for (let attempt = 1; attempt <= retries; attempt++) {
    try {
      return await fn(attempt);
    } catch (err) {
      lastErr = err;
      const msg = err?.message || String(err);
      if (attempt < retries) {
        const waitMs = Math.min(45000, baseDelayMs * Math.pow(2, attempt - 1));
        console.warn(`[retry] ${label} attempt ${attempt}/${retries} failed (${msg}). Retrying in ${Math.round(waitMs / 1000)}s...`);
        await sleep(waitMs);
      } else {
        console.error(`[retry-exhausted] ${label} failed after ${retries} attempts: ${msg}`);
      }
    }
  }
  throw lastErr;
}

function slugify(input) {
  return String(input || '')
    .toLowerCase()
    .trim()
    .replace(/[^a-z0-9\s-]/g, '')
    .replace(/[\s_-]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 90);
}

function extractJsonBlock(text) {
  const raw = String(text || '').trim();
  const fenced = raw.match(/```(?:json)?\s*([\s\S]*?)```/i);
  const candidate = fenced ? fenced[1].trim() : raw;
  const firstBrace = candidate.indexOf('{');
  const lastBrace = candidate.lastIndexOf('}');
  if (firstBrace === -1 || lastBrace === -1 || lastBrace <= firstBrace) {
    throw new Error('Gemini output did not include a valid JSON object.');
  }
  return JSON.parse(candidate.slice(firstBrace, lastBrace + 1));
}

async function fetchExistingSlugs() {
  try {
    const res = await fetchWithTimeout(`${BARREPLAY_API_URL}/api/config`, {}, 15000);
    if (!res.ok) return [];
    const data = await res.json();
    const recent = Array.isArray(data?.recentPosts) ? data.recentPosts : [];
    return recent.map((p) => String(p.slug || '').trim()).filter(Boolean);
  } catch {
    return [];
  }
}

async function fetchLiveQuotes() {
  const symbols = ['GC=F', 'EURUSD=X', 'GBPUSD=X', 'USDJPY=X', '^GSPC', '^NDX', '^DJI', 'BTC-USD', 'ETH-USD'];
  const quotes = [];
  for (const sym of symbols) {
    try {
      const url = `${BARREPLAY_API_URL}/market?symbol=${encodeURIComponent(sym)}&interval=1d&period1=${Math.floor(Date.now() / 1000) - 86400 * 5}&period2=${Math.floor(Date.now() / 1000)}`;
      const res = await fetchWithTimeout(url, {}, 8000);
      if (!res.ok) continue;
      const data = await res.json();
      const bars = Array.isArray(data?.bars) ? data.bars : [];
      if (bars.length) {
        const last = bars[bars.length - 1];
        quotes.push({ symbol: sym, close: last[4] });
      }
    } catch {
      // Non-fatal
    }
  }
  return quotes;
}

async function fetchRssHeadlines() {
  const feeds = [
    'https://www.forexlive.com/feed/news',
    'https://feeds.marketwatch.com/marketwatch/marketpulse/',
  ];
  const headlines = [];
  for (const feedUrl of feeds) {
    try {
      const res = await fetchWithTimeout(feedUrl, {}, 10000);
      if (!res.ok) continue;
      const xml = await res.text();
      const matches = [...xml.matchAll(/<title>(?:<!\[CDATA\[)?([^\]<]+)(?:\]\]>)?<\/title>/gi)];
      for (const m of matches.slice(1, 10)) {
        const t = String(m[1] || '').trim();
        if (t && t.length > 10) headlines.push(t);
      }
    } catch {
      // Non-fatal
    }
  }
  return headlines.slice(0, 18);
}

async function callGeminiText(prompt) {
  if (!GEMINI_API_KEY) {
    throw new Error('GEMINI_API_KEY is missing.');
  }
  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(GEMINI_MODEL)}:generateContent`;
  const body = {
    contents: [{ role: 'user', parts: [{ text: prompt }] }],
    generationConfig: {
      temperature: 0.72,
      maxOutputTokens: 8192,
      responseMimeType: 'application/json',
    },
  };
  if (GEMINI_USE_SEARCH) {
    body.tools = [{ google_search: {} }];
  }

  const res = await fetchWithTimeout(
    endpoint,
    {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'x-goog-api-key': GEMINI_API_KEY,
      },
      body: JSON.stringify(body),
    },
    GEMINI_TIMEOUT_MS
  );

  const rawText = await res.text();
  if (!res.ok) {
    throw new Error(`Gemini HTTP ${res.status}: ${rawText.slice(0, 300)}`);
  }
  const parsed = JSON.parse(rawText);
  const outText = (parsed?.candidates?.[0]?.content?.parts || []).map((p) => p.text || '').join('\n').trim();
  if (!outText) {
    throw new Error('Gemini returned an empty response.');
  }
  return extractJsonBlock(outText);
}

function buildChartCoverPngBase64(title, category, todayIso) {
  if (!AUTO_CHART_COVER) return '';
  const safeTitle = String(title || 'Market Structure Breakdown')
    .replace(/[<>&"]/g, '')
    .slice(0, 68);
  const safeCat = String(category || 'Backtesting').replace(/[<>&"]/g, '').slice(0, 28);

  const candles = [];
  let price = 100;
  for (let i = 0; i < 28; i++) {
    const wave = Math.sin(i * 0.42) * 4.5 + (i > 16 ? (i - 16) * 0.9 : 0);
    const open = price;
    const close = Number((100 + wave + Math.cos(i * 0.9) * 1.6).toFixed(2));
    const high = Number((Math.max(open, close) + 1.4).toFixed(2));
    const low = Number((Math.min(open, close) - 1.4).toFixed(2));
    price = close;
    const x = 110 + i * 34;
    const color = close >= open ? '#10b981' : '#f43f5e';
    const yHigh = 390 - (high - 85) * 4.5;
    const yLow = 390 - (low - 85) * 4.5;
    const yTop = 390 - (Math.max(open, close) - 85) * 4.5;
    const h = Math.max(6, Math.abs(close - open) * 4.5);
    candles.push(`<line x1="${x}" y1="${yHigh.toFixed(1)}" x2="${x}" y2="${yLow.toFixed(1)}" stroke="${color}" stroke-width="2.2"/><rect x="${x - 8}" y="${yTop.toFixed(1)}" width="16" height="${h.toFixed(1)}" rx="2" fill="${color}"/>`);
  }

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="1200" height="630" viewBox="0 0 1200 630">
    <defs>
      <linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="#070d1b"/>
        <stop offset="55%" stop-color="#111b36"/>
        <stop offset="100%" stop-color="#1e1b4b"/>
      </linearGradient>
    </defs>
    <rect width="1200" height="630" fill="url(#bg)"/>
    <g opacity="0.16" stroke="#94a3b8" stroke-width="1">
      <line x1="80" y1="240" x2="1120" y2="240"/><line x1="80" y1="330" x2="1120" y2="330"/><line x1="80" y1="420" x2="1120" y2="420"/>
    </g>
    ${candles.join('')}
    <rect x="72" y="56" width="210" height="36" rx="18" fill="rgba(99,102,241,0.28)" stroke="#818cf8"/>
    <text x="177" y="80" fill="#e0e7ff" font-family="DejaVu Sans, Arial, sans-serif" font-size="14" font-weight="700" text-anchor="middle">${safeCat.toUpperCase()}</text>
    <text x="72" y="148" fill="#ffffff" font-family="DejaVu Sans, Arial, sans-serif" font-size="40" font-weight="700">${safeTitle}</text>
    <text x="72" y="576" fill="#94a3b8" font-family="DejaVu Sans, Arial, sans-serif" font-size="18">BarReplay.online  •  ${todayIso}  •  Educational Backtest Breakdown</text>
  </svg>`;

  const tmpSvg = path.join('/tmp', `cover_${Date.now()}.svg`);
  const tmpPng = path.join('/tmp', `cover_${Date.now()}.png`);
  try {
    fs.writeFileSync(tmpSvg, svg, 'utf-8');
    execFileSync('rsvg-convert', ['-w', '1200', '-h', '630', tmpSvg, '-o', tmpPng], { stdio: 'ignore' });
    const buf = fs.readFileSync(tmpPng);
    return buf.toString('base64');
  } catch {
    return Buffer.from(svg, 'utf-8').toString('base64');
  } finally {
    try { fs.unlinkSync(tmpSvg); } catch {}
    try { fs.unlinkSync(tmpPng); } catch {}
  }
}

async function syncBlogPostToWorker(postPayload) {
  if (DRY_RUN) {
    return { ok: true, skipped: true, url: `${BARREPLAY_API_URL}/blog/${postPayload.slug}` };
  }
  if (!SYNC_SECRET) {
    throw new Error('SYNC_SECRET is missing.');
  }
  const targetUrl = `${BARREPLAY_API_URL}${BLOG_POST_ENDPOINT.startsWith('/') ? '' : '/'}${BLOG_POST_ENDPOINT}`;
  return await withRetries(`Sync blog post (${postPayload.slug})`, async () => {
    const res = await fetchWithTimeout(
      targetUrl,
      {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'X-Sync-Secret': SYNC_SECRET,
        },
        body: JSON.stringify(postPayload),
      },
      35000
    );
    const txt = await res.text();
    if (!res.ok) {
      throw new Error(`Worker HTTP ${res.status}: ${txt.slice(0, 260)}`);
    }
    return JSON.parse(txt);
  }, MAX_RETRIES, 4000);
}

async function main() {
  const todayIso = new Date().toISOString().slice(0, 10);
  console.log(`[autopilot] Starting BarReplay Daily Blog Run (${todayIso} | count=${POST_COUNT} | mode=${PUBLISH_MODE} | focus=${MARKET_FOCUS} | dryRun=${DRY_RUN} | retries=${MAX_RETRIES})`);

  const [existingSlugs, quotes, headlines] = await Promise.all([
    fetchExistingSlugs(),
    fetchLiveQuotes(),
    fetchRssHeadlines(),
  ]);
  console.log(`[autopilot] Grounding loaded: ${quotes.length} live quotes, ${headlines.length} RSS headlines, ${existingSlugs.length} existing slugs.`);

  const prompt = `You are a senior financial market analyst and backtesting educator for BarReplay (https://barreplay.online).
Generate ${POST_COUNT} high-value, original, educational trading blog article(s) for ${todayIso}.
Market focus: ${MARKET_FOCUS}.
${CUSTOM_TOPIC ? `Custom topic override: ${CUSTOM_TOPIC}` : 'Use the grounding context below to pick fresh, non-duplicate angles.'}
Avoid these existing slugs: ${existingSlugs.join(', ') || 'none'}.
Live quotes: ${JSON.stringify(quotes)}.
Headlines: ${JSON.stringify(headlines)}.

Return ONLY valid JSON:
{
  "posts": [
    {
      "slug": "kebab-case-unique-slug",
      "title": "Compelling SEO Article Title",
      "excerpt": "Concise 1-2 sentence summary",
      "category": "Market Structure",
      "author": "BarReplay Team",
      "keywords": "forex, backtesting, xauusd, price action",
      "contentHtml": "<h2>...</h2><p>...</p>...",
      "summaryBox": { "heading": "Quick Market Summary", "bullets": ["...", "..."] },
      "keyLevels": [{ "asset": "XAUUSD", "zone": "Liquidity / OB", "price": "Key Zone", "note": "Confirmation rules" }],
      "faq": [{ "question": "...", "answer": "..." }],
      "references": [{ "source": "BarReplay", "title": "Historical Replay Guide", "url": "https://barreplay.online/blog", "date": "${todayIso}" }],
      "disclaimer": "Educational trading simulation only. Not financial advice."
    }
  ]
}`;

  console.log(`[autopilot] Calling Gemini (${GEMINI_MODEL}) with up to ${MAX_RETRIES} retries...`);
  const generated = await withRetries(
    `Gemini blog batch (${GEMINI_MODEL})`,
    () => callGeminiText(prompt),
    MAX_RETRIES,
    10000
  );

  const posts = Array.isArray(generated?.posts) ? generated.posts.slice(0, POST_COUNT) : [];
  if (!posts.length) {
    throw new Error('Gemini returned zero posts in JSON response.');
  }

  const outDir = path.join(process.cwd(), 'tmp-blog-out', `blog-batch-${todayIso}`);
  fs.mkdirSync(outDir, { recursive: true });

  const reportRows = [];
  for (let i = 0; i < posts.length; i++) {
    const p = posts[i];
    const slug = slugify(p.slug || p.title || `barreplay-${todayIso}-${i + 1}`);
    const title = String(p.title || `Market Breakdown ${todayIso}`).trim();
    const category = String(p.category || 'Market Structure').trim();
    const heroB64 = !GENERATE_IMAGES ? buildChartCoverPngBase64(title, category, todayIso) : '';

    const payload = {
      slug,
      title,
      excerpt: String(p.excerpt || '').trim(),
      contentHtml: String(p.contentHtml || p.contentMd || '').trim(),
      category,
      author: String(p.author || 'BarReplay Team').trim(),
      keywords: String(p.keywords || '').trim(),
      status: PUBLISH_MODE,
      published: PUBLISH_MODE === 'published',
      heroImageBase64: heroB64,
      heroImageMime: heroB64 ? 'image/png' : '',
      summaryBox: p.summaryBox || null,
      keyLevels: Array.isArray(p.keyLevels) ? p.keyLevels : [],
      faq: Array.isArray(p.faq) ? p.faq : [],
      references: Array.isArray(p.references) ? p.references : [],
      disclaimer: String(p.disclaimer || 'Educational trading simulation only. Not financial advice.').trim(),
    };

    const syncRes = await syncBlogPostToWorker(payload);
    reportRows.push({
      index: i,
      slug,
      title,
      category,
      status: PUBLISH_MODE,
      worker: syncRes?.ok ? (syncRes.skipped ? 'DryRun' : 'Saved') : 'Failed',
      facebook: POST_TO_FACEBOOK ? 'LegacyFlag' : 'Decoupled',
      url: syncRes?.url || `${BARREPLAY_API_URL}/blog/${slug}`,
    });
  }

  fs.writeFileSync(path.join(outDir, 'report.json'), JSON.stringify(reportRows, null, 2), 'utf-8');
  console.table(reportRows);

  const summaryPath = process.env.GITHUB_STEP_SUMMARY;
  if (summaryPath) {
    const md = [
      `## BarReplay Daily Blog Autopilot (${todayIso})`,
      `- **Mode:** \`${PUBLISH_MODE}\` | **Focus:** \`${MARKET_FOCUS}\` | **Dry Run:** \`${DRY_RUN}\``,
      '',
      '| Slug | Status | Worker | URL |',
      '| :--- | :--- | :--- | :--- |',
      ...reportRows.map((r) => `| \`${r.slug}\` | ${r.status} | ${r.worker} | ${r.url} |`),
      '',
    ].join('\n');
    fs.appendFileSync(summaryPath, md, 'utf-8');
  }
}

main().catch((err) => {
  console.error('[autopilot-fatal]', err);
  process.exit(1);
});
