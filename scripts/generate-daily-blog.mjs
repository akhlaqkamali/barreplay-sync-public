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
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';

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
const AUTO_CHART_COVER = String(process.env.AUTO_CHART_COVER || 'true').toLowerCase() !== 'false';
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
// Step 3: Automatic Copyright-Safe Hero Cover Generator
//   Priority 1: Gemini Image API (if GENERATE_IMAGES=true & billing enabled)
//   Priority 2: FREE Auto Live Candlestick Chart PNG (real OHLC + 8/21 EMA + OB zones)
// ---------------------------------------------------------------------------
const ASSET_TO_YAHOO = {
  XAUUSD: { ticker: 'GC=F', display: 'XAUUSD', subtitle: 'GOLD SPOT / FUTURES', prefix: '$', decimals: 2 },
  GOLD:   { ticker: 'GC=F', display: 'XAUUSD', subtitle: 'GOLD SPOT / FUTURES', prefix: '$', decimals: 2 },
  XAGUSD: { ticker: 'SI=F', display: 'XAGUSD', subtitle: 'SILVER SPOT / FUTURES', prefix: '$', decimals: 2 },
  SILVER: { ticker: 'SI=F', display: 'XAGUSD', subtitle: 'SILVER SPOT / FUTURES', prefix: '$', decimals: 2 },
  DXY:    { ticker: 'DX-Y.NYB', display: 'DXY', subtitle: 'US DOLLAR INDEX', prefix: '', decimals: 2 },
  EURUSD: { ticker: 'EURUSD=X', display: 'EURUSD', subtitle: 'EURO / US DOLLAR', prefix: '', decimals: 4 },
  GBPUSD: { ticker: 'GBPUSD=X', display: 'GBPUSD', subtitle: 'BRITISH POUND / US DOLLAR', prefix: '', decimals: 4 },
  USDJPY: { ticker: 'USDJPY=X', display: 'USDJPY', subtitle: 'US DOLLAR / JAPANESE YEN', prefix: '', decimals: 2 },
  GBPJPY: { ticker: 'GBPJPY=X', display: 'GBPJPY', subtitle: 'BRITISH POUND / YEN', prefix: '', decimals: 2 },
  EURJPY: { ticker: 'EURJPY=X', display: 'EURJPY', subtitle: 'EURO / JAPANESE YEN', prefix: '', decimals: 2 },
  AUDUSD: { ticker: 'AUDUSD=X', display: 'AUDUSD', subtitle: 'AUSTRALIAN DOLLAR / USD', prefix: '', decimals: 4 },
  NZDUSD: { ticker: 'NZDUSD=X', display: 'NZDUSD', subtitle: 'NEW ZEALAND DOLLAR / USD', prefix: '', decimals: 4 },
  USDCAD: { ticker: 'USDCAD=X', display: 'USDCAD', subtitle: 'US DOLLAR / CANADIAN DOLLAR', prefix: '', decimals: 4 },
  USDCHF: { ticker: 'USDCHF=X', display: 'USDCHF', subtitle: 'US DOLLAR / SWISS FRANC', prefix: '', decimals: 4 },
  NAS100: { ticker: '^NDX', display: 'NAS100', subtitle: 'NASDAQ 100 INDEX', prefix: '', decimals: 1 },
  US100:  { ticker: '^NDX', display: 'NAS100', subtitle: 'NASDAQ 100 INDEX', prefix: '', decimals: 1 },
  USTEC:  { ticker: '^NDX', display: 'NAS100', subtitle: 'NASDAQ 100 INDEX', prefix: '', decimals: 1 },
  US30:   { ticker: '^DJI', display: 'US30', subtitle: 'DOW JONES INDUSTRIAL', prefix: '', decimals: 1 },
  DJ30:   { ticker: '^DJI', display: 'US30', subtitle: 'DOW JONES INDUSTRIAL', prefix: '', decimals: 1 },
  SPX500: { ticker: '^GSPC', display: 'SPX500', subtitle: 'S&P 500 INDEX', prefix: '', decimals: 1 },
  US500:  { ticker: '^GSPC', display: 'SPX500', subtitle: 'S&P 500 INDEX', prefix: '', decimals: 1 },
  BTCUSD: { ticker: 'BTC-USD', display: 'BTCUSD', subtitle: 'BITCOIN / US DOLLAR', prefix: '$', decimals: 0 },
  BTC:    { ticker: 'BTC-USD', display: 'BTCUSD', subtitle: 'BITCOIN / US DOLLAR', prefix: '$', decimals: 0 },
  ETHUSD: { ticker: 'ETH-USD', display: 'ETHUSD', subtitle: 'ETHEREUM / US DOLLAR', prefix: '$', decimals: 2 },
  ETH:    { ticker: 'ETH-USD', display: 'ETHUSD', subtitle: 'ETHEREUM / US DOLLAR', prefix: '$', decimals: 2 },
  SOLUSD: { ticker: 'SOL-USD', display: 'SOLUSD', subtitle: 'SOLANA / US DOLLAR', prefix: '$', decimals: 2 },
  SOL:    { ticker: 'SOL-USD', display: 'SOLUSD', subtitle: 'SOLANA / US DOLLAR', prefix: '$', decimals: 2 },
  USOIL:  { ticker: 'CL=F', display: 'USOIL', subtitle: 'WTI CRUDE OIL', prefix: '$', decimals: 2 },
  WTI:    { ticker: 'CL=F', display: 'USOIL', subtitle: 'WTI CRUDE OIL', prefix: '$', decimals: 2 },
  BRENT:  { ticker: 'BZ=F', display: 'BRENT', subtitle: 'BRENT CRUDE OIL', prefix: '$', decimals: 2 },
};

function escapeXml(str) {
  return String(str == null ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function wrapHeadlineLines(text, maxCharsPerLine = 54, maxLines = 2) {
  const words = String(text || '').trim().split(/\s+/).filter(Boolean);
  if (!words.length) return ['BarReplay Institutional Market Analysis'];
  const lines = [];
  let current = '';
  for (const w of words) {
    const candidate = current ? `${current} ${w}` : w;
    if (candidate.length <= maxCharsPerLine || !current) {
      current = candidate;
    } else {
      lines.push(current);
      current = w;
      if (lines.length >= maxLines) break;
    }
  }
  if (current && lines.length < maxLines) {
    lines.push(current);
  } else if (current && lines.length === maxLines) {
    const last = lines[maxLines - 1];
    if (!last.endsWith('...')) {
      lines[maxLines - 1] = last.slice(0, Math.max(10, maxCharsPerLine - 3)).replace(/\s+\S*$/, '') + '...';
    }
  }
  return lines;
}

function resolvePrimaryAssetInfo(post) {
  const candidates = [];
  if (Array.isArray(post?.assets)) {
    for (const a of post.assets) candidates.push(String(a || '').toUpperCase().replace(/[^A-Z0-9]/g, ''));
  }
  const titleUpper = String(post?.title || '').toUpperCase();
  const catUpper = String(post?.category || '').toUpperCase();
  for (const key of Object.keys(ASSET_TO_YAHOO)) {
    if (titleUpper.includes(key)) candidates.push(key);
  }
  for (const c of candidates) {
    if (ASSET_TO_YAHOO[c]) return ASSET_TO_YAHOO[c];
  }
  if (catUpper.includes('CRYPTO') || titleUpper.includes('BITCOIN') || titleUpper.includes('ETHEREUM')) {
    return ASSET_TO_YAHOO.BTCUSD;
  }
  if (catUpper.includes('INDICES') || titleUpper.includes('NASDAQ') || titleUpper.includes('DOW')) {
    return ASSET_TO_YAHOO.NAS100;
  }
  if (titleUpper.includes('DOLLAR') || titleUpper.includes('EUR')) return ASSET_TO_YAHOO.EURUSD;
  return ASSET_TO_YAHOO.XAUUSD;
}

function formatAssetPrice(val, info) {
  const num = Number(val);
  if (!Number.isFinite(num)) return '';
  const fixed = num.toFixed(info.decimals);
  const parts = fixed.split('.');
  parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return `${info.prefix || ''}${parts.join('.')}`;
}

function computeEmaSeries(closes, period) {
  if (!closes.length) return [];
  const k = 2 / (period + 1);
  const out = [closes[0]];
  for (let i = 1; i < closes.length; i++) {
    out.push(closes[i] * k + out[i - 1] * (1 - k));
  }
  return out;
}

async function fetchCandlesForCover(ticker) {
  const queries = [
    { interval: '1h', range: '5d', tfLabel: 'H1' },
    { interval: '1d', range: '3mo', tfLabel: 'D1' },
  ];
  for (const q of queries) {
    try {
      const url = `https://query1.finance.yahoo.com/v8/finance/chart/${encodeURIComponent(ticker)}?interval=${q.interval}&range=${q.range}`;
      const res = await fetchWithTimeout(url, {}, 12000);
      if (!res.ok) continue;
      const json = await res.json();
      const result = json?.chart?.result?.[0];
      const quote = result?.indicators?.quote?.[0];
      const ts = result?.timestamp || [];
      if (!quote || !ts.length) continue;

      const candles = [];
      for (let i = 0; i < ts.length; i++) {
        const o = Number(quote.open?.[i]);
        const h = Number(quote.high?.[i]);
        const l = Number(quote.low?.[i]);
        const c = Number(quote.close?.[i]);
        if ([o, h, l, c].every((n) => Number.isFinite(n) && n > 0)) {
          candles.push({ t: ts[i], o, h, l, c });
        }
      }
      if (candles.length >= 16) {
        const slice = candles.slice(-52);
        const meta = result?.meta || {};
        const lastClose = Number(meta.regularMarketPrice || slice[slice.length - 1].c);
        const prevClose = Number(meta.chartPreviousClose || meta.previousClose || slice[0].o);
        const pct = prevClose > 0 ? ((lastClose - prevClose) / prevClose) * 100 : 0;
        return { candles: slice, lastClose, pct, tfLabel: q.tfLabel };
      }
    } catch {
      // Try next interval fallback
    }
  }
  return null;
}

function buildSyntheticCandles(basePrice = 100) {
  const candles = [];
  let price = basePrice > 0 ? basePrice : 100;
  const step = price * 0.0045;
  for (let i = 0; i < 48; i++) {
    const wave = Math.sin(i * 0.24) * 1.1 + Math.cos(i * 0.13) * 0.6;
    const o = price;
    const delta = (wave > 0 ? 1 : -1) * step * (0.55 + Math.abs(Math.sin(i * 1.7)) * 0.9);
    const c = Math.max(price * 0.5, o + delta);
    const h = Math.max(o, c) + step * (0.3 + Math.abs(Math.cos(i * 2.1)) * 0.55);
    const l = Math.min(o, c) - step * (0.3 + Math.abs(Math.sin(i * 1.3)) * 0.55);
    candles.push({ t: i, o, h, l, c });
    price = c;
  }
  return { candles, lastClose: price, pct: 0, tfLabel: 'H1' };
}

function buildChartCoverSvg(post, assetInfo, chartData) {
  const W = 1200;
  const H = 675;
  const candles = chartData.candles;
  const closes = candles.map((c) => c.c);
  const ema8 = computeEmaSeries(closes, 8);
  const ema21 = computeEmaSeries(closes, 21);

  let minP = Math.min(...candles.map((c) => c.l));
  let maxP = Math.max(...candles.map((c) => c.h));
  if (!Number.isFinite(minP) || !Number.isFinite(maxP) || maxP <= minP) {
    minP = 95;
    maxP = 105;
  }
  const pad = (maxP - minP) * 0.14;
  minP -= pad;
  maxP += pad;

  const chartL = 54;
  const chartR = 1058;
  const chartT = 158;
  const chartB = 516;
  const chartW = chartR - chartL;
  const chartH = chartB - chartT;

  const yOf = (p) => chartB - ((p - minP) / (maxP - minP)) * chartH;
  const xStep = chartW / candles.length;
  const xCenter = (i) => chartL + (i + 0.5) * xStep;
  const bodyW = Math.max(4, Math.min(13, xStep * 0.58));

  // Horizontal gridlines & right Y-axis labels
  const gridLines = [];
  for (let g = 0; g <= 4; g++) {
    const ratio = g / 4;
    const y = (chartT + ratio * chartH).toFixed(1);
    const priceVal = maxP - ratio * (maxP - minP);
    gridLines.push(
      `<line x1="${chartL}" y1="${y}" x2="${chartR}" y2="${y}" stroke="#1e293b" stroke-width="1" stroke-dasharray="4 5"/>`,
      `<text x="${chartR + 12}" y="${(Number(y) + 4).toFixed(1)}" fill="#64748b" font-family="DejaVu Sans, Arial, sans-serif" font-size="13" font-weight="600">${escapeXml(formatAssetPrice(priceVal, assetInfo))}</text>`
    );
  }

  // Vertical gridlines
  for (let v = 1; v < 6; v++) {
    const x = (chartL + (v / 6) * chartW).toFixed(1);
    gridLines.push(`<line x1="${x}" y1="${chartT}" x2="${x}" y2="${chartB}" stroke="#162033" stroke-width="1"/>`);
  }

  // Highlighted Resistance & Demand OB zones derived from actual swing range
  const realHigh = Math.max(...candles.map((c) => c.h));
  const realLow = Math.min(...candles.map((c) => c.l));
  const zoneBandH = Math.max(16, chartH * 0.085);
  const resY = Math.max(chartT + 2, yOf(realHigh) - 4);
  const supY = Math.min(chartB - zoneBandH - 2, yOf(realLow) - zoneBandH + 4);

  // Candlesticks SVG
  const candleEls = candles.map((c, i) => {
    const cx = xCenter(i);
    const yH = yOf(c.h);
    const yL = yOf(c.l);
    const yO = yOf(c.o);
    const yC = yOf(c.c);
    const up = c.c >= c.o;
    const col = up ? '#10b981' : '#ef4444';
    const top = Math.min(yO, yC);
    const bh = Math.max(2.2, Math.abs(yC - yO));
    return `<line x1="${cx.toFixed(1)}" y1="${yH.toFixed(1)}" x2="${cx.toFixed(1)}" y2="${yL.toFixed(1)}" stroke="${col}" stroke-width="1.6"/>`
      + `<rect x="${(cx - bodyW / 2).toFixed(1)}" y="${top.toFixed(1)}" width="${bodyW.toFixed(1)}" height="${bh.toFixed(1)}" rx="1.5" fill="${col}"/>`;
  }).join('');

  // 8 EMA & 21 EMA polylines
  const ema8Pts = ema8.map((v, i) => `${xCenter(i).toFixed(1)},${yOf(v).toFixed(1)}`).join(' ');
  const ema21Pts = ema21.map((v, i) => `${xCenter(i).toFixed(1)},${yOf(v).toFixed(1)}`).join(' ');

  // Current spot price line + right axis pill
  const spotP = Number.isFinite(chartData.lastClose) ? chartData.lastClose : closes[closes.length - 1];
  const clampedSpot = Math.max(minP, Math.min(maxP, spotP));
  const spotY = yOf(clampedSpot);
  const pct = Number(chartData.pct) || 0;
  const pctPositive = pct >= 0;
  const pctColor = pctPositive ? '#10b981' : '#f87171';
  const pctBg = pctPositive ? '#064e3b' : '#450a0a';
  const pctStr = `${pctPositive ? '+' : ''}${pct.toFixed(2)}%`;
  const spotStr = formatAssetPrice(spotP, assetInfo);

  const catLabel = String(post?.category || 'MARKET ANALYSIS').toUpperCase().slice(0, 26);
  const dateLabel = String(post?.publishedAt || new Date().toISOString().slice(0, 10));
  const titleLines = wrapHeadlineLines(post?.title || `${assetInfo.display} Market Outlook`, 58, 2);

  const titleSvg = titleLines.length === 1
    ? `<text x="74" y="604" fill="#ffffff" font-family="DejaVu Sans, Arial, sans-serif" font-size="27" font-weight="700">${escapeXml(titleLines[0])}</text>`
    : `<text x="74" y="588" fill="#ffffff" font-family="DejaVu Sans, Arial, sans-serif" font-size="25" font-weight="700">${escapeXml(titleLines[0])}</text>
       <text x="74" y="622" fill="#e2e8f0" font-family="DejaVu Sans, Arial, sans-serif" font-size="25" font-weight="700">${escapeXml(titleLines[1])}</text>`;

  return `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
  <defs>
    <linearGradient id="bgGrad" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#060c1a"/>
      <stop offset="55%" stop-color="#0b1428"/>
      <stop offset="100%" stop-color="#111c36"/>
    </linearGradient>
    <linearGradient id="brandGrad" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#6366f1"/>
      <stop offset="100%" stop-color="#a855f7"/>
    </linearGradient>
    <radialGradient id="glowLeft" cx="15%" cy="18%" r="45%">
      <stop offset="0%" stop-color="#38bdf8" stop-opacity="0.16"/>
      <stop offset="100%" stop-color="#38bdf8" stop-opacity="0"/>
    </radialGradient>
    <radialGradient id="glowRight" cx="88%" cy="22%" r="48%">
      <stop offset="0%" stop-color="#8b5cf6" stop-opacity="0.18"/>
      <stop offset="100%" stop-color="#8b5cf6" stop-opacity="0"/>
    </radialGradient>
  </defs>

  <rect width="${W}" height="${H}" fill="url(#bgGrad)"/>
  <rect width="${W}" height="${H}" fill="url(#glowLeft)"/>
  <rect width="${W}" height="${H}" fill="url(#glowRight)"/>
  <rect x="16" y="16" width="${W - 32}" height="${H - 32}" rx="20" fill="none" stroke="#1e293b" stroke-width="1.5"/>

  <!-- Top Header -->
  <rect x="52" y="36" width="38" height="38" rx="10" fill="url(#brandGrad)"/>
  <text x="71" y="61" text-anchor="middle" fill="#ffffff" font-family="DejaVu Sans, Arial, sans-serif" font-size="17" font-weight="700">BR</text>
  <text x="104" y="54" fill="#ffffff" font-family="DejaVu Sans, Arial, sans-serif" font-size="20" font-weight="700">BarReplay</text>
  <text x="104" y="72" fill="#94a3b8" font-family="DejaVu Sans, Arial, sans-serif" font-size="11.5" font-weight="600" letter-spacing="1.2">INSTITUTIONAL MARKET STRUCTURE</text>

  <!-- Category & Date Pills -->
  <rect x="815" y="38" width="210" height="32" rx="16" fill="#1e1b4b" stroke="#6366f1" stroke-width="1"/>
  <text x="920" y="59" text-anchor="middle" fill="#c7d2fe" font-family="DejaVu Sans, Arial, sans-serif" font-size="12" font-weight="700">${escapeXml(catLabel)}</text>
  <rect x="1038" y="38" width="112" height="32" rx="16" fill="#0f172a" stroke="#334155" stroke-width="1"/>
  <text x="1094" y="59" text-anchor="middle" fill="#94a3b8" font-family="DejaVu Sans, Arial, sans-serif" font-size="12" font-weight="600">${escapeXml(dateLabel)}</text>

  <!-- Asset Ticker & Live Spot Banner -->
  <text x="54" y="122" fill="#ffffff" font-family="DejaVu Sans, Arial, sans-serif" font-size="30" font-weight="700">${escapeXml(assetInfo.display)}</text>
  <text x="206" y="114" fill="#38bdf8" font-family="DejaVu Sans, Arial, sans-serif" font-size="13" font-weight="700">${escapeXml(chartData.tfLabel)} LIVE CHART</text>
  <text x="206" y="132" fill="#64748b" font-family="DejaVu Sans, Arial, sans-serif" font-size="11.5" font-weight="600">${escapeXml(assetInfo.subtitle)}</text>

  <text x="530" y="124" fill="#f8fafc" font-family="DejaVu Sans, Arial, sans-serif" font-size="28" font-weight="700">${escapeXml(spotStr)}</text>
  <rect x="698" y="99" width="94" height="30" rx="8" fill="${pctBg}" stroke="${pctColor}" stroke-width="1"/>
  <text x="745" y="119" text-anchor="middle" fill="${pctColor}" font-family="DejaVu Sans, Arial, sans-serif" font-size="14" font-weight="700">${escapeXml(pctStr)}</text>

  <!-- EMA Legend -->
  <line x1="860" y1="114" x2="884" y2="114" stroke="#38bdf8" stroke-width="3"/>
  <text x="892" y="119" fill="#cbd5e1" font-family="DejaVu Sans, Arial, sans-serif" font-size="12.5" font-weight="600">8 EMA</text>
  <line x1="955" y1="114" x2="979" y2="114" stroke="#f59e0b" stroke-width="3"/>
  <text x="987" y="119" fill="#cbd5e1" font-family="DejaVu Sans, Arial, sans-serif" font-size="12.5" font-weight="600">21 EMA</text>
  <rect x="1056" y="106" width="14" height="14" rx="3" fill="#10b981" fill-opacity="0.28" stroke="#10b981" stroke-width="1"/>
  <text x="1077" y="119" fill="#cbd5e1" font-family="DejaVu Sans, Arial, sans-serif" font-size="12.5" font-weight="600">OB Zones</text>

  <!-- Chart Container -->
  <rect x="${chartL}" y="${chartT}" width="${chartW}" height="${chartH}" rx="12" fill="#070e1d" stroke="#1e293b" stroke-width="1.2"/>
  ${gridLines.join('\n  ')}

  <!-- Supply / Resistance Zone -->
  <rect x="${chartL + 1}" y="${resY.toFixed(1)}" width="${chartW - 2}" height="${zoneBandH.toFixed(1)}" fill="#ef4444" fill-opacity="0.11"/>
  <line x1="${chartL}" y1="${resY.toFixed(1)}" x2="${chartR}" y2="${resY.toFixed(1)}" stroke="#ef4444" stroke-opacity="0.55" stroke-width="1" stroke-dasharray="6 4"/>
  <text x="${chartL + 12}" y="${(resY + 14).toFixed(1)}" fill="#fca5a5" font-family="DejaVu Sans, Arial, sans-serif" font-size="11" font-weight="700">SUPPLY / RESISTANCE (${escapeXml(formatAssetPrice(realHigh, assetInfo))})</text>

  <!-- Demand / Order Block Zone -->
  <rect x="${chartL + 1}" y="${supY.toFixed(1)}" width="${chartW - 2}" height="${zoneBandH.toFixed(1)}" fill="#10b981" fill-opacity="0.12"/>
  <line x1="${chartL}" y1="${(supY + zoneBandH).toFixed(1)}" x2="${chartR}" y2="${(supY + zoneBandH).toFixed(1)}" stroke="#10b981" stroke-opacity="0.55" stroke-width="1" stroke-dasharray="6 4"/>
  <text x="${chartL + 12}" y="${(supY + zoneBandH - 6).toFixed(1)}" fill="#6ee7b7" font-family="DejaVu Sans, Arial, sans-serif" font-size="11" font-weight="700">DEMAND OB / SUPPORT (${escapeXml(formatAssetPrice(realLow, assetInfo))})</text>

  <!-- Real Candlesticks -->
  ${candleEls}

  <!-- 8 & 21 EMA Curves -->
  <polyline fill="none" stroke="#f59e0b" stroke-width="2.2" stroke-linejoin="round" points="${ema21Pts}"/>
  <polyline fill="none" stroke="#38bdf8" stroke-width="2.2" stroke-linejoin="round" points="${ema8Pts}"/>

  <!-- Active Spot Price Dashed Line + Right-Axis Tag -->
  <line x1="${chartL}" y1="${spotY.toFixed(1)}" x2="${chartR}" y2="${spotY.toFixed(1)}" stroke="#818cf8" stroke-width="1.4" stroke-dasharray="5 4"/>
  <rect x="${chartR + 6}" y="${(spotY - 12).toFixed(1)}" width="92" height="24" rx="6" fill="#6366f1"/>
  <text x="${chartR + 52}" y="${(spotY + 4).toFixed(1)}" text-anchor="middle" fill="#ffffff" font-family="DejaVu Sans, Arial, sans-serif" font-size="12.5" font-weight="700">${escapeXml(spotStr)}</text>

  <!-- Bottom Headline Strip -->
  <rect x="52" y="542" width="1096" height="98" rx="14" fill="#0f172a" stroke="#1e293b" stroke-width="1.2"/>
  ${titleSvg}
  <text x="1126" y="624" text-anchor="end" fill="#818cf8" font-family="DejaVu Sans, Arial, sans-serif" font-size="13.5" font-weight="700">barreplay.online/blog</text>
</svg>`;
}

function renderSvgToPngBase64(svgText, slug) {
  const tmpBase = path.join(os.tmpdir(), `br-cover-${slug}-${Date.now()}`);
  const svgPath = `${tmpBase}.svg`;
  const pngPath = `${tmpBase}.png`;
  try {
    fs.writeFileSync(svgPath, svgText, 'utf-8');
    execFileSync('rsvg-convert', ['-w', '1200', '-h', '675', '-o', pngPath, svgPath], {
      stdio: 'pipe',
      timeout: 15000,
    });
    const pngBuf = fs.readFileSync(pngPath);
    if (pngBuf && pngBuf.length > 500) {
      return { base64: pngBuf.toString('base64'), mimeType: 'image/png', source: 'Auto Chart PNG' };
    }
  } catch (err) {
    console.warn(`[chart-cover-warn] rsvg-convert unavailable (${err.message}) — falling back to SVG.`);
  } finally {
    try { fs.unlinkSync(svgPath); } catch { /* ignore */ }
    try { fs.unlinkSync(pngPath); } catch { /* ignore */ }
  }
  return {
    base64: Buffer.from(svgText, 'utf-8').toString('base64'),
    mimeType: 'image/svg+xml',
    source: 'Auto Chart SVG',
  };
}

async function generateAutoChartCover(post) {
  if (!AUTO_CHART_COVER) return null;
  try {
    const assetInfo = resolvePrimaryAssetInfo(post);
    let chartData = await fetchCandlesForCover(assetInfo.ticker);
    if (!chartData) {
      const fallbackNum = parseFloat(String(post?.keyLevels?.[0]?.price || '').replace(/[^0-9.]/g, '')) || 100;
      chartData = buildSyntheticCandles(fallbackNum);
    }
    const svgText = buildChartCoverSvg(post, assetInfo, chartData);
    return renderSvgToPngBase64(svgText, post.slug || 'post');
  } catch (err) {
    console.warn(`[chart-cover-warn] Auto chart cover failed: ${err.message}`);
    return null;
  }
}

async function generateHeroImageBase64(post) {
  // Tier 1: Paid Gemini AI Image API (only when explicitly enabled)
  const aiPrompt = post?.heroImage?.aiPrompt;
  if (GENERATE_IMAGES && GEMINI_API_KEY && aiPrompt) {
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

      if (res.ok) {
        const data = await res.json();
        const parts = data?.candidates?.[0]?.content?.parts || [];
        for (const part of parts) {
          const inline = part.inlineData || part.inline_data;
          if (inline?.data) {
            return {
              base64: inline.data,
              mimeType: inline.mimeType || inline.mime_type || 'image/png',
              source: 'Gemini AI Image',
            };
          }
        }
      } else {
        console.warn(`[image-warn] Gemini Image API HTTP ${res.status} — falling back to FREE Auto Chart PNG.`);
      }
    } catch (err) {
      console.warn(`[image-warn] Gemini Image API failed (${err.message}) — falling back to FREE Auto Chart PNG.`);
    }
  }

  // Tier 2: Always-on 100% FREE Live Candlestick Chart Cover PNG
  return await generateAutoChartCover(post);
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

    const heroImg = await generateHeroImageBase64(post);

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
      image: heroImg ? (heroImg.source || 'Generated') : 'None',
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
