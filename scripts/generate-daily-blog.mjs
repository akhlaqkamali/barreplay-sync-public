#!/usr/bin/env node
/**
 * BarReplay Daily Blog & Facebook Autopilot Generator
 * Zero-dependency Node 20+ script for GitHub Actions -> Cloudflare Worker -> Facebook Page.
 *
 * Pipeline:
 *   1. Fetches live RSS headlines (titles + links only, zero copyright scraping)
 *   2. Fetches live spot prices & 24h changes (Gold, Major FX, DXY, NAS100, US30, BTC, ETH)
 *   3. Injects current-month historical seasonality & existing slugs (deduplication)
 *   4. Calls Gemini API (default: gemini-3.8-flash) for 1-3 SEO posts (1,000-1,400 words) in strict JSON
 *   5. Optionally generates 16:9 editorial hero images via Gemini Image API
 *   6. Pushes each post to Cloudflare Worker via POST /api/sync/blog (X-Sync-Secret)
 *   7. Optionally posts live articles to Facebook Page via Meta Graph API v26.0 (+ link in 1st comment)
 */

import fs from 'node:fs';
import path from 'node:path';

// ---------------------------------------------------------------------------
// Configuration from Environment
// ---------------------------------------------------------------------------
const GEMINI_API_KEY = (process.env.GEMINI_API_KEY || '').trim();
const GEMINI_MODEL = (process.env.GEMINI_MODEL || 'gemini-3.8-flash').trim();
const GEMINI_IMAGE_MODEL = (process.env.GEMINI_IMAGE_MODEL || 'gemini-3.1-flash-lite-image').trim();
const GEMINI_USE_SEARCH = process.env.GEMINI_USE_SEARCH === '1' || process.env.GEMINI_USE_SEARCH === 'true';

const BARREPLAY_API_URL = (process.env.BARREPLAY_API_URL || 'https://barreplay.online').trim().replace(/\/+$/, '');
const BLOG_POST_ENDPOINT = (process.env.BLOG_POST_ENDPOINT || '/api/sync/blog').trim();
const SYNC_SECRET = (process.env.SYNC_SECRET || '').trim();

const FB_PAGE_ID = (process.env.FB_PAGE_ID || '').trim();
const FB_PAGE_ACCESS_TOKEN = (process.env.FB_PAGE_ACCESS_TOKEN || '').trim();
const FB_GRAPH_VERSION = (process.env.FB_GRAPH_VERSION || 'v26.0').trim();

const POST_COUNT = Math.max(1, Math.min(3, parseInt(process.env.POST_COUNT || '3', 10) || 3));
const PUBLISH_MODE = (process.env.PUBLISH_MODE || 'draft').trim().toLowerCase() === 'published' ? 'published' : 'draft';
const MARKET_FOCUS = (process.env.MARKET_FOCUS || 'all').trim().toLowerCase();
const POST_TO_FACEBOOK = String(process.env.POST_TO_FACEBOOK || 'false').toLowerCase() === 'true';
const GENERATE_IMAGES = String(process.env.GENERATE_IMAGES || 'false').toLowerCase() === 'true';
const CUSTOM_TOPIC = (process.env.CUSTOM_TOPIC || '').trim();
const DRY_RUN = String(process.env.DRY_RUN || 'false').toLowerCase() === 'true';

const OUT_DIR = path.resolve(process.cwd(), 'tmp-blog-out');

// ---------------------------------------------------------------------------
// 12-Month Historical Seasonality Reference (Confluence Filter)
// ---------------------------------------------------------------------------
const MONTHLY_SEASONALITY = {
  January: 'Gold (XAUUSD) historically shows strong early-year inflows (jewelry restocking & portfolio rebalancing); USD often firms into mid-month; Indices see the "January Effect" capital allocation.',
  February: 'USD frequently finds seasonal support against EUR/GBP; Gold can consolidate after January highs; Equity indices historically see softer mid-February momentum.',
  March: 'Japanese Yen (JPY) often experiences fiscal year-end repatriation volatility; Quarter-end institutional rebalancing drives sharp moves in NAS100/US30 and USD pairs.',
  April: 'GBP historically exhibits one of its strongest seasonal months (UK fiscal year-start & dividend flows); US equities and BTC often show constructive spring momentum.',
  May: 'USD tends to strengthen ("Sell in May" defensive rotation); EURUSD and AUDUSD historically face headwinds while Gold often experiences choppier range conditions.',
  June: 'Mid-year & Q2 institutional rebalancing creates stop-hunts around monthly highs/lows; Forex volatility can compress ahead of summer liquidity shifts.',
  July: 'Summer liquidity thins across European/US desks; Gold often begins building a mid-summer base while NAS100 historically posts strong tech-earnings season rallies.',
  August: 'Holiday-thinned order books amplify sudden war/geopolitical or Jackson Hole headline spikes; Safe-haven assets (Gold, JPY, CHF) historically attract defensive bids.',
  September: 'Historically the weakest seasonal month for US Indices (US30, NAS100) and Bitcoin (BTCUSD), often accompanied by USD strength and Q3 rebalancing.',
  October: 'High-volatility inflection month: Indices and Crypto ("Uptober") frequently transition into Q4 trend expansion while EUR/GBP react to budget & central bank cycles.',
  November: 'USD historically softens late-month around US Thanksgiving liquidity; Gold and US indices (NAS100/US30) often enter sustained year-end accumulation.',
  December: 'Year-end tax-loss harvesting and thin holiday books; Gold (XAUUSD) historically rallies from mid-December into January ("Santa Rally" in Indices; USD often weakens late-month).',
};

// ---------------------------------------------------------------------------
// Live Spot Quotes (Yahoo Finance Public Chart Endpoint)
// ---------------------------------------------------------------------------
const MARKET_TICKERS = [
  { label: 'XAUUSD (Gold Futures)', ticker: 'GC=F' },
  { label: 'DXY (US Dollar Index)', ticker: 'DX-Y.NYB' },
  { label: 'EURUSD', ticker: 'EURUSD=X' },
  { label: 'GBPUSD', ticker: 'GBPUSD=X' },
  { label: 'USDJPY', ticker: 'USDJPY=X' },
  { label: 'NAS100', ticker: '^NDX' },
  { label: 'US30', ticker: '^DJI' },
  { label: 'BTCUSD', ticker: 'BTC-USD' },
  { label: 'ETHUSD', ticker: 'ETH-USD' },
];

const RSS_FEEDS = [
  { name: 'FXStreet', url: 'https://www.fxstreet.com/rss/news' },
  { name: 'ForexLive', url: 'https://www.forexlive.com/feed/news' },
  { name: 'CoinDesk', url: 'https://www.coindesk.com/arc/outboundfeeds/rss/' },
  { name: 'Yahoo Finance Markets', url: 'https://finance.yahoo.com/news/rssindex' },
  { name: 'Google News Geopolitics & Markets', url: 'https://news.google.com/rss/search?q=(gold+OR+forex+OR+fed+OR+war+OR+oil+OR+bitcoin)+market&hl=en-US&gl=US&ceid=US:en' },
];

// ---------------------------------------------------------------------------
// Utility Helpers
// ---------------------------------------------------------------------------
async function fetchWithTimeout(url, options = {}, timeoutMs = 15000) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(url, {
      ...options,
      signal: controller.signal,
      headers: {
        'User-Agent': 'BarReplay-Blog-Autopilot/1.0 (+https://barreplay.online)',
        ...(options.headers || {}),
      },
    });
  } finally {
    clearTimeout(timer);
  }
}

function decodeXmlEntities(str) {
  return String(str || '')
    .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/<[^>]+>/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function slugify(input) {
  return String(input || '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 88);
}

function countWordsFromHtml(html) {
  const text = String(html || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
  return text ? text.split(' ').length : 0;
}

function extractJsonBlock(text) {
  const raw = String(text || '').trim();
  const fenced = raw.match(/```(?:json)?\s*([\s\S]*?)```/i);
  const candidate = fenced ? fenced[1].trim() : raw;
  const firstBrace = candidate.indexOf('{');
  const lastBrace = candidate.lastIndexOf('}');
  if (firstBrace === -1 || lastBrace === -1 || lastBrace <= firstBrace) {
    throw new Error('Model response did not contain a valid JSON object.');
  }
  return JSON.parse(candidate.slice(firstBrace, lastBrace + 1));
}

// ---------------------------------------------------------------------------
// Step 1: Fetch Live Market Context (Quotes + RSS Headlines + Existing Slugs)
// ---------------------------------------------------------------------------
async function fetchSpotQuotes() {
  const results = await Promise.all(
    MARKET_TICKERS.map(async ({ label, ticker }) => {
      try {
        const url = `https://query1.finance.yahoo.com/v8/finance/chart/${encodeURIComponent(ticker)}?interval=1d&range=5d`;
        const res = await fetchWithTimeout(url, {}, 10000);
        if (!res.ok) return null;
        const json = await res.json();
        const meta = json?.chart?.result?.[0]?.meta;
        const quote = json?.chart?.result?.[0]?.indicators?.quote?.[0];
        if (!meta || meta.regularMarketPrice == null) return null;

        const price = Number(meta.regularMarketPrice);
        const prev = Number(meta.chartPreviousClose || meta.previousClose || price);
        const pct = prev > 0 ? ((price - prev) / prev) * 100 : 0;
        const highs = (quote?.high || []).filter((n) => Number.isFinite(n));
        const lows = (quote?.low || []).filter((n) => Number.isFinite(n));
        const wkHigh = highs.length ? Math.max(...highs) : price;
        const wkLow = lows.length ? Math.min(...lows) : price;
        const decimals = price < 10 ? 4 : 2;

        return `${label}: ${price.toFixed(decimals)} (${pct >= 0 ? '+' : ''}${pct.toFixed(2)}% | 5D Range: ${wkLow.toFixed(decimals)}-${wkHigh.toFixed(decimals)})`;
      } catch {
        return null;
      }
    })
  );
  return results.filter(Boolean);
}

async function fetchRssHeadlines() {
  const allItems = [];
  await Promise.all(
    RSS_FEEDS.map(async (feed) => {
      try {
        const res = await fetchWithTimeout(feed.url, {}, 12000);
        if (!res.ok) return;
        const xml = await res.text();
        const itemMatches = xml.match(/<item[\s\S]*?<\/item>/gi) || [];
        for (const block of itemMatches.slice(0, 6)) {
          const titleM = block.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
          const linkM = block.match(/<link[^>]*>([\s\S]*?)<\/link>/i);
          const dateM = block.match(/<pubDate[^>]*>([\s\S]*?)<\/pubDate>/i);
          const title = decodeXmlEntities(titleM ? titleM[1] : '');
          const link = decodeXmlEntities(linkM ? linkM[1] : '');
          const pubDate = decodeXmlEntities(dateM ? dateM[1] : '');
          if (title && link) {
            allItems.push({ source: feed.name, title, url: link, date: pubDate });
          }
        }
      } catch {
        // Ignore transient RSS timeouts
      }
    })
  );
  // Deduplicate by title prefix and cap at 22 headlines
  const seen = new Set();
  const deduped = [];
  for (const item of allItems) {
    const key = item.title.toLowerCase().slice(0, 48);
    if (seen.has(key)) continue;
    seen.add(key);
    deduped.push(item);
    if (deduped.length >= 22) break;
  }
  return deduped;
}

async function fetchExistingSlugs() {
  try {
    const res = await fetchWithTimeout(`${BARREPLAY_API_URL}/api/config`, {}, 12000);
    if (!res.ok) return [];
    const data = await res.json();
    const posts = Array.isArray(data?.recentPosts) ? data.recentPosts : [];
    return posts.map((p) => String(p.slug || '').trim()).filter(Boolean);
  } catch {
    return [];
  }
}

// ---------------------------------------------------------------------------
// Step 2: Build Prompt & Call Gemini API
// ---------------------------------------------------------------------------
function buildPrompt({ todayIso, monthName, seasonalityText, quotes, headlines, existingSlugs }) {
  const focusMap = {
    all: 'Cover a balanced mix across Gold (XAUUSD) & Major Forex pairs, Global Indices (NAS100 / US30), and Crypto (BTCUSD / ETHUSD).',
    gold_forex: 'Focus exclusively on Gold (XAUUSD), DXY, and Major Forex pairs (EURUSD, GBPUSD, USDJPY, GBPJPY).',
    indices: 'Focus exclusively on Global Indices (NAS100, US30, SPX500) and US macro yields/DXY.',
    crypto: 'Focus exclusively on Crypto (BTCUSD, ETHUSD, SOLUSD) and institutional/macro liquidity flows.',
  };
  const focusInstruction = focusMap[MARKET_FOCUS] || focusMap.all;

  const customBlock = CUSTOM_TOPIC
    ? `\nCUSTOM TOPIC OVERRIDE: Prioritize this angle/topic for the batch: "${CUSTOM_TOPIC}"\n`
    : '';

  const quotesBlock = quotes.length
    ? quotes.join('\n')
    : 'Live quote feed unavailable — use exact verified historical context or clearly mark unverified spot prices.';

  const headlinesBlock = headlines.length
    ? headlines.map((h, i) => `${i + 1}. [${h.source}] ${h.title} (${h.date || todayIso}) — ${h.url}`).join('\n')
    : 'No RSS headlines fetched — focus on evergreen structural macro, geopolitical risk frameworks, and current-month seasonality.';

  const avoidSlugsBlock = existingSlugs.length
    ? existingSlugs.join(', ')
    : '(none yet)';

  return `You are an elite Senior Financial Market Analyst, Institutional Price-Action Strategist, and Technical SEO Editor for BarReplay (https://barreplay.online) — a web-based bar-replay backtesting and prop-firm trading simulator.

DATE: ${todayIso}
CURRENT MONTH SEASONALITY (${monthName}): ${seasonalityText}
MARKET FOCUS: ${focusInstruction}
${customBlock}
EXISTING RECENT SLUGS (DO NOT REPEAT THESE TOPICS OR SLUGS):
${avoidSlugsBlock}

LIVE MARKET SNAPSHOT (USE THESE EXACT REAL PRICES — DO NOT INVENT DIFFERENT SPOT PRICES):
${quotesBlock}

TODAY'S LIVE HEADLINES & CATALYSTS (EXTRACT FACTS ONLY — NEVER COPY PHRASING):
${headlinesBlock}

TASK:
Generate EXACTLY ${POST_COUNT} distinct, 100% original, copyright-safe, SEO-optimized blog posts (plus paired Facebook Page posts) as a SINGLE valid JSON object.

STRICT CONTENT & SEO RULES FOR EVERY POST:
1. Length & Structure:
   - Each post's "contentHtml" MUST be 1,000 to 1,400 words of clean semantic HTML (<h2>, <h3>, <p>, <ul>, <li>, <table>, <blockquote>). Do NOT include <h1>, <html>, or <body> tags inside "contentHtml".
   - Include a crisp 3-4 bullet "summaryBox" designed to appear directly below the hero image/headline and above the full article.
   - Target high-intent trader search queries to outrank competitors (FXReplay, Forex Tester, TradeZella, FXStreet).
   - Include a "How to Backtest This Setup on BarReplay" section showing traders how to replay historical news spikes, war headlines, or ${monthName} seasonality to verify statistical edge.
2. Five Mandatory Market Pillars (weave all 5 naturally into every post):
   - Market Structure & Price Levels: Higher-timeframe bias (W1/D1/H4), BOS/CHoCH, Order Blocks (OB), Rejection Blocks (RB), liquidity pools (PDH/PDL, equal highs/lows), 8/21 & 200 EMA context, plus a Key Price Levels table anchored to the LIVE MARKET SNAPSHOT prices above.
   - Macro Fundamentals: Central bank expectations (Fed, ECB, BOE, BOJ), CPI/PCE, NFP, Treasury yields, DXY correlation, or ETF/institutional flows for Crypto/Indices.
   - Big News & Market-Moving Statements/Tweets: Analyze any major breaking headline, central bank remark, or viral political/institutional post from today's headlines above (never fabricate fake tweets; only discuss real catalysts from the provided headlines or real well-known historical precedents).
   - War & Geopolitical Fear (Market Makers vs. Retail): Explain how conflict headlines, sanctions, energy risks, or ceasefire talks create fear/safe-haven flows (Gold, USD, CHF, JPY, Oil, BTC). Explicitly contrast how Market Makers / Institutions sweep liquidity at obvious highs/lows during panic while Retail Traders get trapped chasing vertical headline candles.
   - ${monthName} Seasonality: Explain which currencies, metals, indices, or crypto assets historically gain or struggle during ${monthName} and why, framed clearly as a confluence filter (not a guarantee).
3. Copyright Safety & References:
   - Synthesize 100% original prose from scratch. Zero copied sentences or competitor phrasing.
   - Populate "references" with 3-5 real URLs from the headlines list above or official institutions (federalreserve.gov, bls.gov, ecb.europa.eu, cftc.gov).
   - Include a clear non-financial-advice "disclaimer".
4. Copyright-Safe Hero Image Pack:
   - Provide a detailed watermark-free, text-free 16:9 "aiPrompt" for generating a clean financial editorial banner, plus "chartScreenshotSpec" (exact BarReplay chart view), "stockFallbackQuery", SEO "altText", and "caption".
5. Facebook Post Copy ("facebookPost"):
   - High-retention 1-2 line hook, short scannable bullets (Structure, News/War Catalyst, Market Maker vs. Retail trap, ${monthName} Seasonality), 1 engagement question, CTA pointing to https://barreplay.online/blog/<slug>, and 5-8 targeted hashtags.

RETURN ONLY VALID JSON MATCHING THIS EXACT SCHEMA:
{
  "batchInfo": {
    "generatedDate": "${todayIso}",
    "monthSeasonalityFocus": "${monthName}",
    "postCount": ${POST_COUNT}
  },
  "posts": [
    {
      "slug": "unique-seo-url-slug",
      "title": "Compelling SEO Headline (55-68 chars)",
      "category": "Gold & Forex | Indices | Crypto | Market Structure | Macro & Geopolitics",
      "assets": ["XAUUSD", "DXY"],
      "author": "BarReplay Team",
      "publishedAt": "${todayIso}",
      "readTime": "6 min read",
      "excerpt": "1-2 sentence preview for the blog card (max 160 chars).",
      "seo": {
        "metaTitle": "Under 60 chars with primary keyword",
        "metaDescription": "Under 155 chars with primary keyword and CTA",
        "primaryKeyword": "main target keyword",
        "secondaryKeywords": ["kw1", "kw2", "kw3", "kw4"]
      },
      "heroImage": {
        "aiPrompt": "Detailed 16:9 editorial financial illustration prompt, zero text, zero watermarks, modern dark-navy & gold studio lighting",
        "chartScreenshotSpec": "Symbol, timeframe, OB/RB zones, 8/21 & 200 EMA",
        "stockFallbackQuery": "royalty-free unsplash search query",
        "altText": "SEO descriptive alt text",
        "caption": "Short editorial caption"
      },
      "summaryBox": {
        "heading": "Quick Market Summary",
        "bullets": [
          "Structure & trend takeaway",
          "Fundamental / news / war catalyst takeaway",
          "Market maker vs. retail trap takeaway",
          "${monthName} seasonality & key level takeaway"
        ]
      },
      "keyLevels": [
        { "asset": "XAUUSD", "zone": "Major Resistance", "price": "0.00", "note": "Weekly OB / liquidity pool" },
        { "asset": "XAUUSD", "zone": "Key Pivot", "price": "0.00", "note": "Daily 8/21 EMA confluence" },
        { "asset": "XAUUSD", "zone": "Major Support", "price": "0.00", "note": "H4 demand / invalidation" }
      ],
      "contentHtml": "<h2>...</h2><p>Full 1,000-1,400 word original HTML article...</p>",
      "faq": [
        { "question": "SEO question 1?", "answer": "Concise 2-3 sentence answer." },
        { "question": "SEO question 2?", "answer": "Concise 2-3 sentence answer." },
        { "question": "SEO question 3?", "answer": "Concise 2-3 sentence answer." }
      ],
      "references": [
        { "source": "Publisher", "title": "Report or headline title", "date": "${todayIso}", "url": "https://..." }
      ],
      "disclaimer": "Educational market analysis only. Not financial advice. Trading forex, gold, indices, and crypto involves substantial risk of loss.",
      "facebookPost": {
        "hook": "1-2 line scroll-stopping opener",
        "body": "Scannable multi-line Facebook post body with bullet points",
        "engagementQuestion": "Question to drive comments",
        "cta": "Read the full breakdown & key levels on BarReplay",
        "hashtags": ["#XAUUSD", "#ForexTrading", "#PriceAction", "#Backtesting", "#BarReplay"],
        "imagePrompt": "Clean 1:1 financial editorial illustration prompt, no text, no watermarks"
      }
    }
  ]
}`;
}

async function callGeminiText(prompt) {
  if (!GEMINI_API_KEY) {
    throw new Error('Missing GEMINI_API_KEY secret. Create a free key at https://aistudio.google.com/apikey and add it to GitHub Secrets.');
  }

  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(GEMINI_MODEL)}:generateContent`;
  const body = {
    contents: [{ role: 'user', parts: [{ text: prompt }] }],
    generationConfig: {
      temperature: 0.65,
      maxOutputTokens: 24576,
      responseMimeType: 'application/json',
    },
  };

  if (GEMINI_USE_SEARCH) {
    body.tools = [{ google_search: {} }];
    delete body.generationConfig.responseMimeType; // Some endpoints disallow JSON mode combined with search tool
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
    180000
  );

  const rawText = await res.text();
  if (!res.ok) {
    throw new Error(`Gemini API HTTP ${res.status} (${GEMINI_MODEL}): ${rawText.slice(0, 500)}`);
  }

  const data = JSON.parse(rawText);
  const parts = data?.candidates?.[0]?.content?.parts || [];
  const textOut = parts.map((p) => p.text || '').join('\n').trim();
  if (!textOut) {
    throw new Error(`Gemini API returned empty candidates: ${rawText.slice(0, 400)}`);
  }

  return extractJsonBlock(textOut);
}

// ---------------------------------------------------------------------------
// Step 3: Optional AI Hero Image Generation (Gemini Image API)
// ---------------------------------------------------------------------------
async function generateHeroImageBase64(aiPrompt) {
  if (!GENERATE_IMAGES || !GEMINI_API_KEY || !aiPrompt) return null;
  try {
    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(GEMINI_IMAGE_MODEL)}:generateContent`;
    const body = {
      contents: [
        {
          role: 'user',
          parts: [
            {
              text: `${aiPrompt}. Wide 16:9 editorial financial cover art, ultra-clean studio lighting, zero text, zero words, zero logos, zero watermarks.`,
            },
          ],
        },
      ],
      generationConfig: {
        responseModalities: ['IMAGE'],
      },
    };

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
      90000
    );

    if (!res.ok) {
      console.warn(`[image-warn] Gemini Image API HTTP ${res.status} — skipping hero image.`);
      return null;
    }

    const data = await res.json();
    const parts = data?.candidates?.[0]?.content?.parts || [];
    for (const part of parts) {
      const inline = part.inlineData || part.inline_data;
      if (inline?.data) {
        return {
          base64: inline.data,
          mimeType: inline.mimeType || inline.mime_type || 'image/png',
        };
      }
    }
    return null;
  } catch (err) {
    console.warn(`[image-warn] Hero image generation failed: ${err.message}`);
    return null;
  }
}

// ---------------------------------------------------------------------------
// Step 4: Normalize & Validate Post Payload
// ---------------------------------------------------------------------------
function normalizePost(raw, idx, todayIso, usedSlugs) {
  const title = String(raw?.title || `Market Analysis Update ${idx + 1}`).trim();
  let slug = slugify(raw?.slug || title || `market-analysis-${todayIso}-${idx + 1}`);
  if (!slug) slug = `market-analysis-${todayIso}-${idx + 1}`;
  if (usedSlugs.has(slug)) {
    slug = `${slug}-${todayIso.replace(/-/g, '')}`;
  }
  usedSlugs.add(slug);

  const summaryBullets = Array.isArray(raw?.summaryBox?.bullets)
    ? raw.summaryBox.bullets.map((b) => String(b).trim()).filter(Boolean)
    : [];

  const summaryHtml = summaryBullets.length
    ? `<aside class="br-post-summary"><strong>${String(raw?.summaryBox?.heading || 'Quick Market Summary')}</strong><ul>${summaryBullets.map((b) => `<li>${b}</li>`).join('')}</ul></aside>`
    : '';

  const contentHtml = String(raw?.contentHtml || '').trim();
  const wordCount = countWordsFromHtml(contentHtml);
  const readMins = Math.max(3, Math.round(wordCount / 210));

  return {
    slug,
    title,
    category: String(raw?.category || 'Market Structure').trim(),
    assets: Array.isArray(raw?.assets) ? raw.assets : [],
    author: String(raw?.author || 'BarReplay Team').trim(),
    publishedAt: String(raw?.publishedAt || todayIso).trim(),
    readTime: raw?.readTime || `${readMins} min read`,
    excerpt: String(raw?.excerpt || summaryBullets[0] || title).trim().slice(0, 180),
    status: PUBLISH_MODE,
    wordCount,
    seo: raw?.seo || {
      metaTitle: title.slice(0, 60),
      metaDescription: String(raw?.excerpt || title).slice(0, 155),
      primaryKeyword: '',
      secondaryKeywords: [],
    },
    heroImage: raw?.heroImage || {},
    summaryBox: {
      heading: String(raw?.summaryBox?.heading || 'Quick Market Summary'),
      bullets: summaryBullets,
    },
    summaryHtml,
    keyLevels: Array.isArray(raw?.keyLevels) ? raw.keyLevels : [],
    contentHtml,
    faq: Array.isArray(raw?.faq) ? raw.faq : [],
    references: Array.isArray(raw?.references) ? raw.references : [],
    disclaimer:
      String(raw?.disclaimer || '').trim() ||
      'Educational market analysis only. Not financial advice. Trading carries substantial risk of loss.',
    facebookPost: raw?.facebookPost || null,
  };
}

// ---------------------------------------------------------------------------
// Step 5: Push Post to BarReplay Cloudflare Worker
// ---------------------------------------------------------------------------
async function pushToCloudflareWorker(post, heroImageObj) {
  if (DRY_RUN) {
    return { ok: true, skipped: true, reason: 'DRY_RUN=true' };
  }
  if (!SYNC_SECRET) {
    return { ok: false, skipped: true, reason: 'Missing SYNC_SECRET — saved locally to artifact only.' };
  }

  const endpointPath = BLOG_POST_ENDPOINT.startsWith('/') ? BLOG_POST_ENDPOINT : `/${BLOG_POST_ENDPOINT}`;
  const url = `${BARREPLAY_API_URL}${endpointPath}`;

  const payload = {
    ...post,
    heroImageBase64: heroImageObj?.base64 || null,
    heroImageMime: heroImageObj?.mimeType || null,
  };

  const res = await fetchWithTimeout(
    url,
    {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-Sync-Secret': SYNC_SECRET,
      },
      body: JSON.stringify(payload),
    },
    30000
  );

  const text = await res.text();
  if (!res.ok) {
    throw new Error(`Worker POST ${endpointPath} failed (HTTP ${res.status}): ${text.slice(0, 350)}`);
  }

  try {
    return JSON.parse(text);
  } catch {
    return { ok: true, raw: text };
  }
}

// ---------------------------------------------------------------------------
// Step 6: Auto-Post Live Article to Facebook Page (Meta Graph API v26.0)
// ---------------------------------------------------------------------------
async function postToFacebookPage(post, workerRes) {
  if (DRY_RUN || !POST_TO_FACEBOOK || PUBLISH_MODE !== 'published') {
    return { skipped: true, reason: PUBLISH_MODE !== 'published' ? 'Draft mode' : 'Disabled' };
  }
  if (!FB_PAGE_ID || !FB_PAGE_ACCESS_TOKEN) {
    return { skipped: true, reason: 'FB_PAGE_ID or FB_PAGE_ACCESS_TOKEN not configured' };
  }
  if (!post.facebookPost) {
    return { skipped: true, reason: 'No facebookPost copy generated' };
  }

  const fb = post.facebookPost;
  const blogUrl = `${BARREPLAY_API_URL}/blog/${encodeURIComponent(post.slug)}`;
  const hashtags = Array.isArray(fb.hashtags) ? fb.hashtags.join(' ') : '';
  const caption = [
    fb.hook,
    '',
    fb.body,
    '',
    fb.engagementQuestion,
    '',
    `${fb.cta || 'Read the full breakdown & key levels on BarReplay'} (link in 1st comment 👇)`,
    '',
    hashtags,
  ]
    .filter((line) => line !== null && line !== undefined)
    .join('\n')
    .trim();

  const heroUrl = workerRes?.heroImageUrl || workerRes?.imageUrl || '';

  let postId = null;
  if (heroUrl && /^https?:\/\//i.test(heroUrl)) {
    // Post photo with caption for higher organic feed reach
    const params = new URLSearchParams({
      url: heroUrl,
      caption,
      access_token: FB_PAGE_ACCESS_TOKEN,
    });
    const res = await fetchWithTimeout(
      `https://graph.facebook.com/${FB_GRAPH_VERSION}/${encodeURIComponent(FB_PAGE_ID)}/photos`,
      { method: 'POST', body: params },
      25000
    );
    const data = await res.json();
    if (!res.ok || data.error) {
      throw new Error(`FB /photos error: ${JSON.stringify(data.error || data)}`);
    }
    postId = data.post_id || data.id;

    // Put external blog link in the first comment to avoid reach suppression
    if (postId) {
      const commentParams = new URLSearchParams({
        message: `Full chart levels, fundamentals & backtest guide: ${blogUrl}`,
        access_token: FB_PAGE_ACCESS_TOKEN,
      });
      await fetchWithTimeout(
        `https://graph.facebook.com/${FB_GRAPH_VERSION}/${encodeURIComponent(postId)}/comments`,
        { method: 'POST', body: commentParams },
        20000
      ).catch((e) => console.warn(`[fb-comment-warn] ${e.message}`));
    }
  } else {
    // Link post fallback when no hero image URL is hosted yet
    const params = new URLSearchParams({
      message: `${caption.replace(' (link in 1st comment 👇)', '')}\n\n${blogUrl}`,
      link: blogUrl,
      access_token: FB_PAGE_ACCESS_TOKEN,
    });
    const res = await fetchWithTimeout(
      `https://graph.facebook.com/${FB_GRAPH_VERSION}/${encodeURIComponent(FB_PAGE_ID)}/feed`,
      { method: 'POST', body: params },
      25000
    );
    const data = await res.json();
    if (!res.ok || data.error) {
      throw new Error(`FB /feed error: ${JSON.stringify(data.error || data)}`);
    }
    postId = data.id;
  }

  return { ok: true, postId, blogUrl };
}

// ---------------------------------------------------------------------------
// Main Runner
// ---------------------------------------------------------------------------
async function main() {
  const now = new Date();
  const todayIso = now.toISOString().slice(0, 10);
  const monthName = now.toLocaleString('en-US', { month: 'long', timeZone: 'UTC' });
  const seasonalityText = MONTHLY_SEASONALITY[monthName] || '';

  console.log(`[autopilot] Starting BarReplay Daily Blog Run (${todayIso} | count=${POST_COUNT} | mode=${PUBLISH_MODE} | focus=${MARKET_FOCUS} | dryRun=${DRY_RUN})`);

  const [quotes, headlines, existingSlugs] = await Promise.all([
    fetchSpotQuotes(),
    fetchRssHeadlines(),
    fetchExistingSlugs(),
  ]);

  console.log(`[autopilot] Grounding loaded: ${quotes.length} live quotes, ${headlines.length} RSS headlines, ${existingSlugs.length} existing slugs.`);

  const prompt = buildPrompt({
    todayIso,
    monthName,
    seasonalityText,
    quotes,
    headlines,
    existingSlugs,
  });

  console.log(`[autopilot] Calling Gemini (${GEMINI_MODEL})...`);
  const generated = await callGeminiText(prompt);
  const rawPosts = Array.isArray(generated?.posts) ? generated.posts : [];
  if (!rawPosts.length) {
    throw new Error('Gemini returned zero posts inside "posts" array.');
  }

  fs.mkdirSync(OUT_DIR, { recursive: true });
  const usedSlugs = new Set(existingSlugs);
  const reportRows = [];
  const finalPosts = [];

  for (let i = 0; i < rawPosts.length; i++) {
    const post = normalizePost(rawPosts[i], i, todayIso, usedSlugs);
    finalPosts.push(post);

    if (post.wordCount < 900) {
      console.warn(`[warn] Post "${post.slug}" is ${post.wordCount} words (target 1,000-1,400).`);
    }

    const heroImg = await generateHeroImageBase64(post.heroImage?.aiPrompt);

    let workerResult;
    try {
      workerResult = await pushToCloudflareWorker(post, heroImg);
    } catch (err) {
      console.error(`[worker-err] ${post.slug}: ${err.message}`);
      workerResult = { ok: false, error: err.message };
    }

    let fbResult = { skipped: true, reason: 'Worker push did not succeed' };
    if (workerResult?.ok && !workerResult?.skipped) {
      try {
        fbResult = await postToFacebookPage(post, workerResult);
      } catch (err) {
        console.error(`[fb-err] ${post.slug}: ${err.message}`);
        fbResult = { ok: false, error: err.message };
      }
    }

    reportRows.push({
      slug: post.slug,
      title: post.title,
      category: post.category,
      words: post.wordCount,
      status: post.status,
      image: heroImg ? 'Generated' : 'Prompt Only',
      worker: workerResult?.skipped ? `Skipped (${workerResult.reason})` : (workerResult?.ok ? 'Saved' : `Failed: ${workerResult?.error}`),
      facebook: fbResult?.skipped ? `Skipped (${fbResult.reason})` : (fbResult?.ok ? `Posted (${fbResult.postId})` : `Failed: ${fbResult?.error}`),
    });
  }

  // Save full JSON output artifact for backup / manual import
  const outFile = path.join(OUT_DIR, `blog-batch-${todayIso}.json`);
  fs.writeFileSync(
    outFile,
    JSON.stringify(
      {
        batchInfo: {
          generatedDate: todayIso,
          monthSeasonalityFocus: monthName,
          publishMode: PUBLISH_MODE,
          model: GEMINI_MODEL,
          postCount: finalPosts.length,
        },
        posts: finalPosts,
      },
      null,
      2
    ),
    'utf-8'
  );
  console.log(`[autopilot] Saved JSON artifact to ${outFile}`);

  // Write GitHub Actions Job Summary table
  const summaryPath = process.env.GITHUB_STEP_SUMMARY;
  if (summaryPath) {
    const md = [
      `## BarReplay Daily Blog Autopilot (${todayIso})`,
      `- **Mode:** \`${PUBLISH_MODE}\` | **Model:** \`${GEMINI_MODEL}\` | **Dry Run:** \`${DRY_RUN}\``,
      '',
      '| Title | Slug | Category | Words | Image | Cloudflare | Facebook |',
      '| :--- | :--- | :--- | ---: | :--- | :--- | :--- |',
      ...reportRows.map(
        (r) => `| ${r.title.replace(/\|/g, '-')} | \`${r.slug}\` | ${r.category} | ${r.words} | ${r.image} | ${r.worker} | ${r.facebook} |`
      ),
      '',
    ].join('\n');
    fs.appendFileSync(summaryPath, md, 'utf-8');
  }

  console.table(reportRows);

  const workerFailed = reportRows.some((r) => r.worker.startsWith('Failed:'));
  if (workerFailed && !DRY_RUN) {
    process.exitCode = 1;
  }
}

main().catch((err) => {
  console.error('[autopilot-fatal]', err);
  process.exit(1);
});
