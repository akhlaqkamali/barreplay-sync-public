#!/usr/bin/env node
/**
 * BarReplay Daily Blog Autopilot (v2.0 — Multi-Model Fallback + Market Rotation + Pro Chart Covers)
 * Zero-dependency Node 20+ script for GitHub Actions -> Gemini -> Cloudflare Worker (/api/sync/blog).
 *
 * Features:
 *   - Automatic Gemini model fallback chain (recovers from HTTP 503 UNAVAILABLE / 429 / 404)
 *   - Strict market-based categories (Gold, Forex, Crypto, Indices) with automatic rotation so
 *     consecutive runs never repeat the same market back-to-back
 *   - Pro 1200x630 live-data BarReplay chart covers (real OHLC candles via /market when available,
 *     EMA curves, volume bars, shaded liquidity zone, and BarReplay Risk-Reward PnL box)
 */

import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const GEMINI_API_KEY = (process.env.GEMINI_API_KEY || '').trim();
const GEMINI_MODEL = (process.env.GEMINI_MODEL || 'gemini-3.8-flash').trim();
const GEMINI_FALLBACK_ENV = (process.env.GEMINI_FALLBACK_MODELS || '').trim();
const GEMINI_USE_SEARCH = (process.env.GEMINI_USE_SEARCH || '0').trim() === '1';

const DEFAULT_FALLBACK_MODELS = [
  GEMINI_MODEL,
  'gemini-4-hydrogen',
  'gemini-3.5-flash-lite',
  'gemini-3.6-flash',
  'gemini-3-flash-preview',
];

const GEMINI_MODEL_CHAIN = Array.from(
  new Set(
    (GEMINI_FALLBACK_ENV
      ? [GEMINI_MODEL, ...GEMINI_FALLBACK_ENV.split(',').map((s) => s.trim())]
      : DEFAULT_FALLBACK_MODELS
    ).filter(Boolean)
  )
);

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

const MARKET_ROTATION = ['Gold', 'Forex', 'Indices', 'Crypto'];

const MARKET_THEMES = {
  Gold: {
    accent: '#f59e0b',
    accentSoft: 'rgba(245,158,11,0.16)',
    accentBorder: 'rgba(245,158,11,0.55)',
    badgeText: '#fef3c7',
    defaultSymbol: 'XAUUSD',
    yahooSymbol: 'GC=F',
    tf: '1H',
    decimals: 2,
    fallbackPrice: 2650.0,
    volatility: 6.5,
  },
  Forex: {
    accent: '#6366f1',
    accentSoft: 'rgba(99,102,241,0.18)',
    accentBorder: 'rgba(129,140,248,0.55)',
    badgeText: '#e0e7ff',
    defaultSymbol: 'EURUSD',
    yahooSymbol: 'EURUSD=X',
    tf: '1H',
    decimals: 4,
    fallbackPrice: 1.085,
    volatility: 0.0018,
  },
  Indices: {
    accent: '#10b981',
    accentSoft: 'rgba(16,185,129,0.16)',
    accentBorder: 'rgba(52,211,153,0.55)',
    badgeText: '#d1fae5',
    defaultSymbol: 'US100',
    yahooSymbol: '^NDX',
    tf: '1H',
    decimals: 1,
    fallbackPrice: 21450.0,
    volatility: 48.0,
  },
  Crypto: {
    accent: '#f97316',
    accentSoft: 'rgba(249,115,22,0.16)',
    accentBorder: 'rgba(251,146,60,0.55)',
    badgeText: '#ffedd5',
    defaultSymbol: 'BTCUSD',
    yahooSymbol: 'BTC-USD',
    tf: '4H',
    decimals: 0,
    fallbackPrice: 94500.0,
    volatility: 520.0,
  },
};

const SYMBOL_TO_YAHOO = {
  XAUUSD: { yahoo: 'GC=F', decimals: 2, category: 'Gold', tf: '1H' },
  GOLD: { yahoo: 'GC=F', decimals: 2, category: 'Gold', tf: '1H' },
  XAGUSD: { yahoo: 'SI=F', decimals: 2, category: 'Gold', tf: '1H' },
  EURUSD: { yahoo: 'EURUSD=X', decimals: 4, category: 'Forex', tf: '1H' },
  GBPUSD: { yahoo: 'GBPUSD=X', decimals: 4, category: 'Forex', tf: '1H' },
  USDJPY: { yahoo: 'USDJPY=X', decimals: 2, category: 'Forex', tf: '1H' },
  AUDUSD: { yahoo: 'AUDUSD=X', decimals: 4, category: 'Forex', tf: '1H' },
  USDCAD: { yahoo: 'USDCAD=X', decimals: 4, category: 'Forex', tf: '1H' },
  GBPJPY: { yahoo: 'GBPJPY=X', decimals: 2, category: 'Forex', tf: '1H' },
  US100: { yahoo: '^NDX', decimals: 1, category: 'Indices', tf: '1H' },
  NAS100: { yahoo: '^NDX', decimals: 1, category: 'Indices', tf: '1H' },
  NASDAQ: { yahoo: '^NDX', decimals: 1, category: 'Indices', tf: '1H' },
  US500: { yahoo: '^GSPC', decimals: 1, category: 'Indices', tf: '1H' },
  SPX500: { yahoo: '^GSPC', decimals: 1, category: 'Indices', tf: '1H' },
  US30: { yahoo: '^DJI', decimals: 1, category: 'Indices', tf: '1H' },
  BTCUSD: { yahoo: 'BTC-USD', decimals: 0, category: 'Crypto', tf: '4H' },
  BTC: { yahoo: 'BTC-USD', decimals: 0, category: 'Crypto', tf: '4H' },
  ETHUSD: { yahoo: 'ETH-USD', decimals: 1, category: 'Crypto', tf: '4H' },
  ETH: { yahoo: 'ETH-USD', decimals: 1, category: 'Crypto', tf: '4H' },
};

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
        'User-Agent': 'BarReplay-Blog-Autopilot/2.0 (+https://barreplay.online)',
        ...(options.headers || {}),
      },
    });
  } finally {
    clearTimeout(timer);
  }
}

async function withRetries(label, fn, retries = MAX_RETRIES, baseDelayMs = 6000) {
  let lastErr;
  for (let attempt = 1; attempt <= retries; attempt++) {
    try {
      return await fn(attempt);
    } catch (err) {
      lastErr = err;
      const msg = err?.message || String(err);
      if (attempt < retries) {
        const waitMs = Math.min(40000, baseDelayMs * Math.pow(2, attempt - 1));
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

function escapeXml(str) {
  return String(str == null ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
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

function normalizeMarketCategory(rawCat, title = '', slug = '', keywords = '') {
  const cat = String(rawCat || '').trim().toLowerCase();
  if (cat === 'gold' || cat === 'xauusd' || cat === 'metals') return 'Gold';
  if (cat === 'forex' || cat === 'fx' || cat === 'currencies') return 'Forex';
  if (cat === 'crypto' || cat === 'cryptocurrency' || cat === 'bitcoin') return 'Crypto';
  if (cat === 'indices' || cat === 'index' || cat === 'stocks' || cat === 'us indices') return 'Indices';

  const hay = `${rawCat} ${title} ${slug} ${keywords}`.toLowerCase();
  if (/\b(xauusd|xau|gold|silver|xagusd|gc=f|bullion)\b/.test(hay)) return 'Gold';
  if (/\b(btc|btcusd|bitcoin|eth|ethusd|ethereum|sol|crypto|altcoin)\b/.test(hay)) return 'Crypto';
  if (/\b(us100|nas100|nasdaq|ndx|us30|dow|dji|us500|spx|s&p|indices|index)\b/.test(hay)) return 'Indices';
  if (/\b(eurusd|gbpusd|usdjpy|audusd|usdcad|usdchf|gbpjpy|eurjpy|forex|fx|dxy|dollar)\b/.test(hay)) return 'Forex';
  return 'Gold';
}

function pickTargetMarkets(recentPosts, count) {
  if (MARKET_FOCUS && MARKET_FOCUS !== 'all') {
    const fixed = normalizeMarketCategory(MARKET_FOCUS, MARKET_FOCUS, '', '');
    return Array.from({ length: count }, () => fixed);
  }
  const recentCats = (recentPosts || []).map((p) =>
    normalizeMarketCategory(p.category, p.title, p.slug, '')
  );
  const latestCat = recentCats[0] || '';
  const startIdx = latestCat ? (MARKET_ROTATION.indexOf(latestCat) + 1) % MARKET_ROTATION.length : 0;

  const picked = [];
  for (let i = 0; i < count; i++) {
    picked.push(MARKET_ROTATION[(startIdx + i) % MARKET_ROTATION.length]);
  }
  return picked;
}

function detectChartSymbol(post, category) {
  const hay = `${post.symbol || ''} ${post.title || ''} ${post.slug || ''} ${post.keywords || ''} ${(post.keyLevels || []).map((k) => k.asset || '').join(' ')}`.toUpperCase();
  const candidates = [
    'XAUUSD', 'XAGUSD', 'EURUSD', 'GBPUSD', 'USDJPY', 'GBPJPY', 'AUDUSD', 'USDCAD',
    'US100', 'NAS100', 'US500', 'SPX500', 'US30', 'BTCUSD', 'ETHUSD',
  ];
  for (const sym of candidates) {
    if (hay.includes(sym)) {
      const displaySym = sym === 'NAS100' ? 'US100' : (sym === 'SPX500' ? 'US500' : sym);
      const info = SYMBOL_TO_YAHOO[displaySym] || SYMBOL_TO_YAHOO[sym];
      return {
        symbol: displaySym,
        yahoo: info.yahoo,
        decimals: info.decimals,
        tf: info.tf,
      };
    }
  }
  if (/\bGOLD\b/.test(hay)) return { symbol: 'XAUUSD', yahoo: 'GC=F', decimals: 2, tf: '1H' };
  if (/\bNASDAQ\b/.test(hay)) return { symbol: 'US100', yahoo: '^NDX', decimals: 1, tf: '1H' };
  if (/\bBITCOIN\b|\bBTC\b/.test(hay)) return { symbol: 'BTCUSD', yahoo: 'BTC-USD', decimals: 0, tf: '4H' };
  if (/\bETHEREUM\b|\bETH\b/.test(hay)) return { symbol: 'ETHUSD', yahoo: 'ETH-USD', decimals: 1, tf: '4H' };

  const theme = MARKET_THEMES[category] || MARKET_THEMES.Gold;
  return {
    symbol: theme.defaultSymbol,
    yahoo: theme.yahooSymbol,
    decimals: theme.decimals,
    tf: theme.tf,
  };
}

async function fetchRecentPostsFromConfig() {
  try {
    const res = await fetchWithTimeout(`${BARREPLAY_API_URL}/api/config`, {}, 15000);
    if (!res.ok) return [];
    const data = await res.json();
    return Array.isArray(data?.recentPosts) ? data.recentPosts : [];
  } catch {
    return [];
  }
}

async function fetchLiveQuotes() {
  const symbols = ['GC=F', 'EURUSD=X', 'GBPUSD=X', 'USDJPY=X', '^GSPC', '^NDX', '^DJI', 'BTC-USD', 'ETH-USD'];
  const quotes = [];
  for (const sym of symbols) {
    try {
      const nowSec = Math.floor(Date.now() / 1000);
      const url = `${BARREPLAY_API_URL}/market?symbol=${encodeURIComponent(sym)}&interval=1d&period1=${nowSec - 86400 * 6}&period2=${nowSec}`;
      const res = await fetchWithTimeout(url, {}, 8000);
      if (!res.ok) continue;
      const data = await res.json();
      const bars = Array.isArray(data?.bars) ? data.bars : [];
      if (bars.length) {
        const last = bars[bars.length - 1];
        const prev = bars.length > 1 ? bars[bars.length - 2] : last;
        const chgPct = prev[4] ? Number((((last[4] - prev[4]) / prev[4]) * 100).toFixed(2)) : 0;
        quotes.push({ symbol: sym, close: Number(last[4]), changePct: chgPct });
      }
    } catch {
      // Non-fatal
    }
  }
  return quotes;
}

async function fetchChartCandlesForCover(yahooSym) {
  const nowSec = Math.floor(Date.now() / 1000);
  const attempts = [
    { interval: '1h', lookbackSec: 86400 * 7 },
    { interval: '1d', lookbackSec: 86400 * 90 },
  ];
  for (const cfg of attempts) {
    try {
      const url = `${BARREPLAY_API_URL}/market?symbol=${encodeURIComponent(yahooSym)}&interval=${cfg.interval}&period1=${nowSec - cfg.lookbackSec}&period2=${nowSec}`;
      const res = await fetchWithTimeout(url, {}, 10000);
      if (!res.ok) continue;
      const data = await res.json();
      const raw = Array.isArray(data?.bars) ? data.bars : [];
      const clean = raw
        .map((b) => ({
          t: Number(b[0]),
          o: Number(b[1]),
          h: Number(b[2]),
          l: Number(b[3]),
          c: Number(b[4]),
          v: Math.max(0, Number(b[5]) || 0),
        }))
        .filter((b) => Number.isFinite(b.o) && Number.isFinite(b.h) && Number.isFinite(b.l) && Number.isFinite(b.c) && b.h >= b.l && b.c > 0);
      if (clean.length >= 24) {
        return clean.slice(-42);
      }
    } catch {
      // Fall through to next interval or synthetic generator
    }
  }
  return [];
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

// ---------------------------------------------------------------------------
// Multi-Model Gemini Text Caller with Automatic 503 / 429 / 404 Fallback
// ---------------------------------------------------------------------------
async function callGeminiTextWithFallback(prompt) {
  if (!GEMINI_API_KEY) {
    throw new Error('GEMINI_API_KEY is missing.');
  }

  let lastErr = null;
  for (const model of GEMINI_MODEL_CHAIN) {
    const attemptsPerModel = Math.min(2, MAX_RETRIES);
    for (let attempt = 1; attempt <= attemptsPerModel; attempt++) {
      try {
        const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`;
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
        if (res.ok) {
          const parsed = JSON.parse(rawText);
          const outText = (parsed?.candidates?.[0]?.content?.parts || []).map((p) => p.text || '').join('\n').trim();
          if (!outText) {
            throw new Error(`Gemini (${model}) returned an empty response.`);
          }
          const jsonOut = extractJsonBlock(outText);
          if (model !== GEMINI_MODEL_CHAIN[0]) {
            console.log(`[autopilot] Succeeded via fallback model: ${model}`);
          }
          return { data: jsonOut, modelUsed: model };
        }

        lastErr = new Error(`Gemini HTTP ${res.status} (${model}): ${rawText.slice(0, 320)}`);

        if (res.status === 503 || res.status === 429) {
          console.warn(`[autopilot] ${model} returned HTTP ${res.status} (attempt ${attempt}/${attemptsPerModel}).`);
          if (attempt < attemptsPerModel) {
            await sleep(10000);
            continue;
          }
          console.warn(`[autopilot] Switching from ${model} to next fallback model...`);
          break;
        }

        if (res.status === 404 || res.status === 400) {
          console.warn(`[autopilot] ${model} unavailable/unsupported (HTTP ${res.status}). Moving to next fallback model...`);
          break;
        }

        throw lastErr;
      } catch (err) {
        lastErr = err;
        const msg = err?.message || String(err);
        if (attempt < attemptsPerModel) {
          console.warn(`[retry] ${model} attempt ${attempt}/${attemptsPerModel} failed (${msg}). Retrying in 8s...`);
          await sleep(8000);
        } else {
          console.warn(`[autopilot] ${model} exhausted (${msg}). Trying next fallback model...`);
        }
      }
    }
  }

  throw lastErr || new Error('All Gemini fallback models failed.');
}

// ---------------------------------------------------------------------------
// Pro BarReplay 1200x630 Chart Cover Renderer (Real OHLC + EMA + Liquidity Zone + RR Box)
// ---------------------------------------------------------------------------
function synthesizeRealisticCandles(basePrice, vol, seedStr, bullishBias = true) {
  let seed = 0;
  for (let i = 0; i < seedStr.length; i++) seed = (seed * 31 + seedStr.charCodeAt(i)) >>> 0;
  const rand = () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 4294967296;
  };

  const count = 42;
  const bars = [];
  let p = basePrice * (bullishBias ? 0.988 : 1.012);

  for (let i = 0; i < count; i++) {
    let drift = 0;
    if (i < 16) drift = (bullishBias ? -0.18 : 0.18) * vol;
    else if (i < 22) drift = (bullishBias ? -0.55 : 0.55) * vol; // Liquidity sweep leg
    else if (i < 31) drift = (bullishBias ? 0.72 : -0.72) * vol; // Impulsive BOS displacement
    else if (i < 35) drift = (bullishBias ? -0.32 : 0.32) * vol; // Retest into OB / FVG
    else drift = (bullishBias ? 0.52 : -0.52) * vol;             // Continuation

    const noise = (rand() - 0.5) * vol * 1.15;
    const o = p;
    const c = Math.max(basePrice * 0.5, o + drift + noise);
    const wickUp = (0.2 + rand() * 0.75) * vol;
    const wickDn = (0.2 + rand() * 0.75) * vol;
    const h = Math.max(o, c) + wickUp;
    const l = Math.min(o, c) - wickDn;
    const v = Math.round(120 + rand() * 480 + (i >= 21 && i <= 29 ? 320 : 0));
    bars.push({ o, h, l, c, v });
    p = c;
  }
  return bars;
}

function calcEma(values, period) {
  const out = [];
  const k = 2 / (period + 1);
  let ema = values[0];
  for (let i = 0; i < values.length; i++) {
    ema = i === 0 ? values[i] : values[i] * k + ema * (1 - k);
    out.push(ema);
  }
  return out;
}

function fmtPriceAxis(val, decimals) {
  const n = Number(val);
  if (!Number.isFinite(n)) return '0';
  if (decimals === 0) return Math.round(n).toLocaleString('en-US');
  return n.toLocaleString('en-US', { minimumFractionDigits: decimals, maximumFractionDigits: decimals });
}

function buildChartCoverAsset({ category, symbolInfo, setupTag, candles, quotes, todayIso, slug }) {
  if (!AUTO_CHART_COVER) return { base64: '', mime: '' };

  const theme = MARKET_THEMES[category] || MARKET_THEMES.Gold;
  const quoteMatch = (quotes || []).find((q) => q.symbol === symbolInfo.yahoo);
  const livePx = quoteMatch?.close || theme.fallbackPrice;

  const isBearishHint = /\b(short|sell|bearish|breakdown|rejection|supply|drop|crash|dump)\b/i.test(`${setupTag} ${slug}`);
  const bars = (candles && candles.length >= 24)
    ? candles.slice(-42)
    : synthesizeRealisticCandles(livePx, theme.volatility, `${slug}-${todayIso}`, !isBearishHint);

  const n = bars.length;
  const plotL = 56;
  const plotR = 1068;
  const plotT = 104;
  const plotB = 532;
  const plotW = plotR - plotL;
  const plotH = plotB - plotT;

  let minP = Infinity;
  let maxP = -Infinity;
  let maxV = 1;
  for (const b of bars) {
    if (b.l < minP) minP = b.l;
    if (b.h > maxP) maxP = b.h;
    if (b.v > maxV) maxV = b.v;
  }
  const padP = Math.max((maxP - minP) * 0.14, (maxP || 1) * 0.0015);
  minP -= padP;
  maxP += padP;
  const spanP = Math.max(1e-9, maxP - minP);

  const slotW = plotW / n;
  const bodyW = Math.max(8, Math.min(15, slotW * 0.58));
  const toX = (i) => plotL + slotW * (i + 0.5);
  const toY = (p) => plotT + ((maxP - p) / spanP) * plotH;

  const closes = bars.map((b) => b.c);
  const ema20 = calcEma(closes, 12);
  const ema50 = calcEma(closes, 26);

  // Determine directional bias from recent displacement for clean RR PnL box
  const lastBar = bars[n - 1];
  const refBar = bars[Math.max(0, n - 10)];
  const isLong = lastBar.c >= refBar.o;

  // Shaded Liquidity / Key Structure Zone (anchored near swing low or swing high in middle third)
  let zonePxTop = 0;
  let zonePxBot = 0;
  const midSlice = bars.slice(Math.floor(n * 0.25), Math.floor(n * 0.72));
  if (isLong) {
    const swingLow = Math.min(...midSlice.map((b) => b.l));
    zonePxBot = swingLow;
    zonePxTop = swingLow + spanP * 0.09;
  } else {
    const swingHigh = Math.max(...midSlice.map((b) => b.h));
    zonePxTop = swingHigh;
    zonePxBot = swingHigh - spanP * 0.09;
  }
  const zy1 = Math.max(plotT + 6, Math.min(plotB - 26, toY(zonePxTop)));
  const zy2 = Math.max(zy1 + 18, Math.min(plotB - 8, toY(zonePxBot)));

  // BarReplay Signature Risk-Reward PnL Box on rightmost 9 candles
  const boxStartIdx = Math.max(0, n - 10);
  const boxX = toX(boxStartIdx) - bodyW * 0.6;
  const boxW = Math.max(120, plotR - boxX - 8);
  const entryPx = bars[boxStartIdx].c;
  const riskDist = spanP * 0.13;
  const rewardDist = riskDist * 2.4;
  const slPx = isLong ? Math.max(minP + spanP * 0.04, entryPx - riskDist) : Math.min(maxP - spanP * 0.04, entryPx + riskDist);
  const tpPx = isLong ? Math.min(maxP - spanP * 0.04, entryPx + rewardDist) : Math.max(minP + spanP * 0.04, entryPx - rewardDist);
  const entryY = toY(entryPx);
  const slY = toY(slPx);
  const tpY = toY(tpPx);

  const tpRectY = Math.min(entryY, tpY);
  const tpRectH = Math.max(18, Math.abs(tpY - entryY));
  const slRectY = Math.min(entryY, slY);
  const slRectH = Math.max(14, Math.abs(slY - entryY));

  // Gridlines + 4 right-axis price labels
  const gridLines = [];
  const axisLabels = [];
  for (let g = 0; g <= 4; g++) {
    const frac = g / 4;
    const y = plotT + frac * plotH;
    const pVal = maxP - frac * spanP;
    gridLines.push(`<line x1="${plotL}" y1="${y.toFixed(1)}" x2="${plotR}" y2="${y.toFixed(1)}" stroke="#334155" stroke-opacity="0.34" stroke-width="1" stroke-dasharray="4 5"/>`);
    axisLabels.push(`<text x="${plotR + 14}" y="${(y + 4).toFixed(1)}" fill="#94a3b8" font-family="DejaVu Sans, Arial, sans-serif" font-size="14" font-weight="600">${escapeXml(fmtPriceAxis(pVal, symbolInfo.decimals))}</text>`);
  }

  // Vertical subtle session lines
  const vLines = [0.25, 0.5, 0.75].map((f) => {
    const x = plotL + plotW * f;
    return `<line x1="${x.toFixed(1)}" y1="${plotT}" x2="${x.toFixed(1)}" y2="${plotB}" stroke="#334155" stroke-opacity="0.22" stroke-width="1"/>`;
  });

  // Volume histogram + OHLC candles
  const volSvg = [];
  const candleSvg = [];
  for (let i = 0; i < n; i++) {
    const b = bars[i];
    const cx = toX(i);
    const up = b.c >= b.o;
    const col = up ? '#089981' : '#f23645';

    const vh = maxV > 0 ? Math.max(3, (b.v / maxV) * 58) : 6;
    volSvg.push(`<rect x="${(cx - bodyW / 2).toFixed(1)}" y="${(plotB - vh).toFixed(1)}" width="${bodyW.toFixed(1)}" height="${vh.toFixed(1)}" rx="1.5" fill="${col}" fill-opacity="0.22"/>`);

    const yh = toY(b.h);
    const yl = toY(b.l);
    const yo = toY(b.o);
    const yc = toY(b.c);
    const bt = Math.min(yo, yc);
    const bh = Math.max(3.5, Math.abs(yc - yo));

    candleSvg.push(`<line x1="${cx.toFixed(1)}" y1="${yh.toFixed(1)}" x2="${cx.toFixed(1)}" y2="${yl.toFixed(1)}" stroke="${col}" stroke-width="2.1" stroke-linecap="round"/>`);
    candleSvg.push(`<rect x="${(cx - bodyW / 2).toFixed(1)}" y="${bt.toFixed(1)}" width="${bodyW.toFixed(1)}" height="${bh.toFixed(1)}" rx="1.8" fill="${col}"/>`);
  }

  const ema20Pts = ema20.map((v, i) => `${toX(i).toFixed(1)},${toY(v).toFixed(1)}`).join(' ');
  const ema50Pts = ema50.map((v, i) => `${toX(i).toFixed(1)},${toY(v).toFixed(1)}`).join(' ');

  const lastY = toY(lastBar.c);
  const lastPriceStr = fmtPriceAxis(lastBar.c, symbolInfo.decimals);
  const safeCatUpper = escapeXml(String(category || 'GOLD').toUpperCase());
  const safeSymLabel = escapeXml(`${symbolInfo.symbol} · ${symbolInfo.tf}`);
  const cleanTag = String(setupTag || 'Market Structure').replace(/[^\w\s&/+.-]/g, '').trim().slice(0, 26) || 'Market Structure';
  const safeTag = escapeXml(cleanTag);
  const catPillW = Math.max(92, safeCatUpper.length * 11 + 32);
  const tagPillW = Math.max(150, cleanTag.length * 8.6 + 34);

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="1200" height="630" viewBox="0 0 1200 630">
  <defs>
    <linearGradient id="bgGrad" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#070c18"/>
      <stop offset="55%" stop-color="#0d1528"/>
      <stop offset="100%" stop-color="#131c36"/>
    </linearGradient>
    <radialGradient id="glowL" cx="14%" cy="18%" r="48%">
      <stop offset="0%" stop-color="${theme.accent}" stop-opacity="0.16"/>
      <stop offset="100%" stop-color="${theme.accent}" stop-opacity="0"/>
    </radialGradient>
    <radialGradient id="glowR" cx="84%" cy="80%" r="45%">
      <stop offset="0%" stop-color="#6366f1" stop-opacity="0.14"/>
      <stop offset="100%" stop-color="#6366f1" stop-opacity="0"/>
    </radialGradient>
  </defs>

  <!-- Canvas & Ambient Glow -->
  <rect width="1200" height="630" fill="url(#bgGrad)"/>
  <rect width="1200" height="630" fill="url(#glowL)"/>
  <rect width="1200" height="630" fill="url(#glowR)"/>

  <!-- Inner Chart Frame -->
  <rect x="34" y="88" width="1132" height="466" rx="16" fill="#091020" fill-opacity="0.82" stroke="#1e293b" stroke-width="1.5"/>

  <!-- Gridlines & Price Axis -->
  ${vLines.join('\n  ')}
  ${gridLines.join('\n  ')}
  <line x1="${plotR}" y1="${plotT}" x2="${plotR}" y2="${plotB}" stroke="#1e293b" stroke-width="1.4"/>
  ${axisLabels.join('\n  ')}

  <!-- Shaded Key Structure / Liquidity Zone -->
  <rect x="${plotL}" y="${zy1.toFixed(1)}" width="${plotW}" height="${(zy2 - zy1).toFixed(1)}" fill="${theme.accentSoft}" stroke="${theme.accentBorder}" stroke-width="1.2" stroke-dasharray="6 5"/>
  <rect x="${plotL + 10}" y="${(zy1 + 4).toFixed(1)}" width="154" height="20" rx="4" fill="#091020" fill-opacity="0.86"/>
  <text x="${plotL + 18}" y="${(zy1 + 18).toFixed(1)}" fill="${theme.accent}" font-family="DejaVu Sans, Arial, sans-serif" font-size="11" font-weight="800" letter-spacing="0.6">KEY LIQUIDITY ZONE</text>

  <!-- BarReplay Risk-Reward PnL Box -->
  <rect x="${boxX.toFixed(1)}" y="${tpRectY.toFixed(1)}" width="${boxW.toFixed(1)}" height="${tpRectH.toFixed(1)}" fill="#089981" fill-opacity="0.16" stroke="#089981" stroke-opacity="0.55" stroke-width="1.3"/>
  <rect x="${boxX.toFixed(1)}" y="${slRectY.toFixed(1)}" width="${boxW.toFixed(1)}" height="${slRectH.toFixed(1)}" fill="#f23645" fill-opacity="0.16" stroke="#f23645" stroke-opacity="0.55" stroke-width="1.3"/>
  <line x1="${boxX.toFixed(1)}" y1="${entryY.toFixed(1)}" x2="${(boxX + boxW).toFixed(1)}" y2="${entryY.toFixed(1)}" stroke="#60a5fa" stroke-width="1.5" stroke-dasharray="5 4"/>
  <rect x="${(boxX + boxW - 70).toFixed(1)}" y="${(tpRectY + 6).toFixed(1)}" width="62" height="22" rx="6" fill="#089981"/>
  <text x="${(boxX + boxW - 39).toFixed(1)}" y="${(tpRectY + 21).toFixed(1)}" fill="#ffffff" font-family="DejaVu Sans, Arial, sans-serif" font-size="12" font-weight="800" text-anchor="middle">2.4R TP</text>

  <!-- Volume Histogram -->
  ${volSvg.join('\n  ')}

  <!-- EMA Curves -->
  <polyline fill="none" stroke="#a855f7" stroke-opacity="0.72" stroke-width="2" points="${ema50Pts}"/>
  <polyline fill="none" stroke="#38bdf8" stroke-opacity="0.92" stroke-width="2.4" points="${ema20Pts}"/>

  <!-- OHLC Candles -->
  ${candleSvg.join('\n  ')}

  <!-- Current Price Line & Axis Pill -->
  <line x1="${plotL}" y1="${lastY.toFixed(1)}" x2="${plotR}" y2="${lastY.toFixed(1)}" stroke="${lastBar.c >= lastBar.o ? '#089981' : '#f23645'}" stroke-opacity="0.6" stroke-width="1.2" stroke-dasharray="3 4"/>
  <rect x="${plotR + 4}" y="${(lastY - 13).toFixed(1)}" width="110" height="26" rx="6" fill="${lastBar.c >= lastBar.o ? '#089981' : '#f23645'}"/>
  <text x="${plotR + 59}" y="${(lastY + 5).toFixed(1)}" fill="#ffffff" font-family="DejaVu Sans, Arial, sans-serif" font-size="13.5" font-weight="800" text-anchor="middle">${escapeXml(lastPriceStr)}</text>

  <!-- Top Header HUD (Zero Overflow, Crisp at Thumbnail Scale) -->
  <rect x="34" y="24" width="${catPillW}" height="38" rx="19" fill="${theme.accentSoft}" stroke="${theme.accentBorder}" stroke-width="1.5"/>
  <text x="${34 + catPillW / 2}" y="48" fill="${theme.badgeText}" font-family="DejaVu Sans, Arial, sans-serif" font-size="15" font-weight="800" letter-spacing="1" text-anchor="middle">${safeCatUpper}</text>

  <text x="${50 + catPillW}" y="51" fill="#f8fafc" font-family="DejaVu Sans, Arial, sans-serif" font-size="28" font-weight="900">${safeSymLabel}</text>

  <rect x="${1166 - tagPillW}" y="26" width="${tagPillW}" height="34" rx="17" fill="#1e293b" stroke="#334155" stroke-width="1.2"/>
  <text x="${1166 - tagPillW / 2}" y="48" fill="#cbd5e1" font-family="DejaVu Sans, Arial, sans-serif" font-size="14" font-weight="700" text-anchor="middle">${safeTag}</text>

  <!-- Bottom Brand Footer -->
  <rect x="34" y="572" width="28" height="28" rx="7" fill="#4f46e5"/>
  <polygon points="44,579 56,586 44,593" fill="#ffffff"/>
  <text x="72" y="592" fill="#e2e8f0" font-family="DejaVu Sans, Arial, sans-serif" font-size="17" font-weight="800">BarReplay</text>
  <text x="176" y="592" fill="#64748b" font-family="DejaVu Sans, Arial, sans-serif" font-size="15" font-weight="600">Market Desk  •  ${escapeXml(todayIso)}</text>
  <text x="1166" y="592" fill="#94a3b8" font-family="DejaVu Sans, Arial, sans-serif" font-size="15" font-weight="700" text-anchor="end">barreplay.online</text>
</svg>`;

  const tmpDir = os.tmpdir();
  const stamp = `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
  const tmpSvg = path.join(tmpDir, `cover_${stamp}.svg`);
  const tmpPng = path.join(tmpDir, `cover_${stamp}.png`);
  try {
    fs.writeFileSync(tmpSvg, svg, 'utf-8');
    execFileSync('rsvg-convert', ['-w', '1200', '-h', '630', tmpSvg, '-o', tmpPng], { stdio: 'ignore' });
    const buf = fs.readFileSync(tmpPng);
    return { base64: buf.toString('base64'), mime: 'image/png' };
  } catch {
    return { base64: Buffer.from(svg, 'utf-8').toString('base64'), mime: 'image/svg+xml' };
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
  console.log(`[autopilot] Starting BarReplay Daily Blog Run (${todayIso} | count=${POST_COUNT} | mode=${PUBLISH_MODE} | focus=${MARKET_FOCUS} | dryRun=${DRY_RUN} | models=${GEMINI_MODEL_CHAIN.join(' -> ')})`);

  const [recentPosts, quotes, headlines] = await Promise.all([
    fetchRecentPostsFromConfig(),
    fetchLiveQuotes(),
    fetchRssHeadlines(),
  ]);
  const existingSlugs = recentPosts.map((p) => String(p.slug || '').trim()).filter(Boolean);
  const targetMarkets = pickTargetMarkets(recentPosts, POST_COUNT);
  console.log(`[autopilot] Grounding loaded: ${quotes.length} live quotes, ${headlines.length} RSS headlines, ${existingSlugs.length} existing slugs | Target market(s): ${targetMarkets.join(', ')}`);

  const prompt = `You are a senior financial market analyst and price-action educator for BarReplay (https://barreplay.online).
Generate ${POST_COUNT} high-value, original, SEO-friendly market analysis & backtesting article(s) for ${todayIso}.

STRICT CATEGORY & DIVERSITY RULES:
- Assign each post to one of these EXACT target market categories in order: ${JSON.stringify(targetMarkets)}.
- Allowed values for "category" are ONLY: "Gold", "Forex", "Crypto", "Indices". Never use "Backtesting", "Prop Firms", or "Market Structure" as the category.
- Include the primary trading pair symbol in "symbol" (e.g., "XAUUSD", "EURUSD", "GBPUSD", "USDJPY", "US100", "US30", "US500", "BTCUSD", "ETHUSD") matching its category.
- Include a crisp 2-3 word "chartTag" (e.g., "Liquidity Sweep", "NY Open Breakout", "Range Deviation", "HTF Order Block") for the chart cover badge.
${CUSTOM_TOPIC ? `- Custom topic override: ${CUSTOM_TOPIC}` : '- Pick fresh, timely angles from the live quotes and headlines below. Do NOT repeat recent slugs or repeat the same symbol.'}

Avoid these existing slugs: ${existingSlugs.join(', ') || 'none'}.
Live quotes: ${JSON.stringify(quotes)}.
Recent headlines: ${JSON.stringify(headlines)}.

Return ONLY valid JSON:
{
  "posts": [
    {
      "slug": "kebab-case-unique-slug",
      "title": "Compelling SEO Article Title (55-68 chars)",
      "excerpt": "Concise 1-2 sentence summary (120-160 chars)",
      "category": "${targetMarkets[0]}",
      "symbol": "XAUUSD",
      "chartTag": "Liquidity Sweep",
      "author": "BarReplay Desk",
      "keywords": "xauusd, gold analysis, price action, forex backtesting, barreplay",
      "contentHtml": "<h2>...</h2><p>...</p><ul><li>...</li></ul>",
      "summaryBox": { "heading": "Quick Market Summary", "bullets": ["...", "..."] },
      "keyLevels": [{ "asset": "XAUUSD", "zone": "Liquidity / OB", "price": "Key Zone", "note": "Confirmation rules" }],
      "faq": [{ "question": "...", "answer": "..." }],
      "references": [{ "source": "BarReplay", "title": "Replay This Setup Free", "url": "https://barreplay.online/", "date": "${todayIso}" }],
      "disclaimer": "Educational market analysis & simulated backtesting only. Not financial advice."
    }
  ]
}`;

  console.log(`[autopilot] Calling Gemini with fallback chain (${GEMINI_MODEL_CHAIN.join(' -> ')})...`);
  const { data: generated, modelUsed } = await callGeminiTextWithFallback(prompt);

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
    const category = normalizeMarketCategory(p.category || targetMarkets[i], title, slug, p.keywords || '');
    const symbolInfo = detectChartSymbol(p, category);
    const setupTag = String(p.chartTag || p.keyLevels?.[0]?.zone || 'Price Action Setup').trim();

    let coverAsset = { base64: '', mime: '' };
    if (!GENERATE_IMAGES && AUTO_CHART_COVER) {
      const candles = await fetchChartCandlesForCover(symbolInfo.yahoo);
      coverAsset = buildChartCoverAsset({
        category,
        symbolInfo,
        setupTag,
        candles,
        quotes,
        todayIso,
        slug,
      });
    }

    const payload = {
      slug,
      title,
      excerpt: String(p.excerpt || '').trim(),
      contentHtml: String(p.contentHtml || p.contentMd || '').trim(),
      category,
      author: String(p.author || 'BarReplay Desk').trim(),
      keywords: String(p.keywords || '').trim(),
      status: PUBLISH_MODE,
      published: PUBLISH_MODE === 'published',
      heroImageBase64: coverAsset.base64,
      heroImageMime: coverAsset.mime,
      summaryBox: p.summaryBox || null,
      keyLevels: Array.isArray(p.keyLevels) ? p.keyLevels : [],
      faq: Array.isArray(p.faq) ? p.faq : [],
      references: Array.isArray(p.references) ? p.references : [],
      disclaimer: String(p.disclaimer || 'Educational market analysis & simulated backtesting only. Not financial advice.').trim(),
    };

    const syncRes = await syncBlogPostToWorker(payload);
    reportRows.push({
      index: i,
      slug,
      symbol: symbolInfo.symbol,
      category,
      model: modelUsed,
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
      `- **Model Used:** \`${modelUsed}\` | **Mode:** \`${PUBLISH_MODE}\` | **Focus:** \`${MARKET_FOCUS}\` | **Dry Run:** \`${DRY_RUN}\``,
      '',
      '| Slug | Market | Symbol | Status | Worker | URL |',
      '| :--- | :--- | :--- | :--- | :--- | :--- |',
      ...reportRows.map((r) => `| \`${r.slug}\` | ${r.category} | ${r.symbol} | ${r.status} | ${r.worker} | ${r.url} |`),
      '',
    ].join('\n');
    fs.appendFileSync(summaryPath, md, 'utf-8');
  }
}

main().catch((err) => {
  console.error('[autopilot-fatal]', err);
  process.exit(1);
});
