#!/usr/bin/env node
/**
 * BarReplay Daily Social Media Autopilot (v2.0 — Multi-Model Fallback + Market-Aware Hashtags)
 * Zero-dependency Node 20+ script for GitHub Actions -> Facebook Page / Instagram / X.
 *
 * Features:
 *   - Independent of blog generation (shares the latest published post or TARGET_SLUG)
 *   - Automatic Gemini model fallback chain on HTTP 503 / 429 / 404 + safe templated fallback copy
 *   - Market-aware hashtags (Gold / Forex / Crypto / Indices) and clean UTF-8 copy
 *   - Supports Facebook photo + first-comment blog link (for better organic reach)
 */

import crypto from 'node:crypto';
import fs from 'node:fs';

// ---------------------------------------------------------------------------
// Configuration from Environment
// ---------------------------------------------------------------------------
const GEMINI_API_KEY = (process.env.GEMINI_API_KEY || '').trim();
const GEMINI_MODEL = (process.env.GEMINI_MODEL || 'gemini-3.8-flash').trim();
const GEMINI_FALLBACK_ENV = (process.env.GEMINI_FALLBACK_MODELS || '').trim();
const BARREPLAY_API_URL = (process.env.BARREPLAY_API_URL || 'https://barreplay.online').trim().replace(/\/+$/, '');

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

const FB_PAGE_ID = (process.env.FB_PAGE_ID || '').trim();
const FB_PAGE_ACCESS_TOKEN = (process.env.FB_PAGE_ACCESS_TOKEN || '').trim();
const FB_GRAPH_VERSION = (process.env.FB_GRAPH_VERSION || 'v26.0').trim();

const IG_BUSINESS_ACCOUNT_ID = (process.env.IG_BUSINESS_ACCOUNT_ID || '').trim();
const IG_ACCESS_TOKEN = (process.env.IG_ACCESS_TOKEN || FB_PAGE_ACCESS_TOKEN || '').trim();

const X_API_KEY = (process.env.X_API_KEY || '').trim();
const X_API_SECRET = (process.env.X_API_SECRET || '').trim();
const X_ACCESS_TOKEN = (process.env.X_ACCESS_TOKEN || '').trim();
const X_ACCESS_TOKEN_SECRET = (process.env.X_ACCESS_TOKEN_SECRET || '').trim();

const SOCIAL_CHANNEL = (process.env.SOCIAL_CHANNEL || 'facebook').trim().toLowerCase();
const TARGET_SLUG = (process.env.TARGET_SLUG || '').trim();
const CUSTOM_TOPIC = (process.env.CUSTOM_TOPIC || '').trim();
const POST_TO_FACEBOOK = String(process.env.POST_TO_FACEBOOK || 'true').toLowerCase() === 'true';
const DRY_RUN = String(process.env.DRY_RUN || 'false').toLowerCase() === 'true';

const MAX_RETRIES = Math.max(1, parseInt(process.env.MAX_RETRIES || '3', 10) || 3);

// ---------------------------------------------------------------------------
// Retry & Timeout Helpers
// ---------------------------------------------------------------------------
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
        'User-Agent': 'BarReplay-Social-Autopilot/2.0 (+https://barreplay.online)',
        ...(options.headers || {}),
      },
    });
  } finally {
    clearTimeout(timer);
  }
}

async function withRetries(label, fn, retries = MAX_RETRIES, baseDelayMs = 4000) {
  let lastErr;
  for (let attempt = 1; attempt <= retries; attempt++) {
    try {
      return await fn(attempt);
    } catch (err) {
      lastErr = err;
      const msg = err?.message || String(err);
      if (attempt < retries) {
        const waitMs = baseDelayMs * Math.pow(2, attempt - 1);
        console.warn(`[retry] ${label} attempt ${attempt}/${retries} failed (${msg}). Retrying in ${Math.round(waitMs / 1000)}s...`);
        await sleep(waitMs);
      } else {
        console.error(`[retry-exhausted] ${label} failed after ${retries} attempts: ${msg}`);
      }
    }
  }
  throw lastErr;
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

function getDefaultHashtags(category, title = '') {
  const hay = `${category} ${title}`.toLowerCase();
  if (/\b(gold|xauusd|xau|silver)\b/.test(hay)) {
    return ['#XAUUSD', '#GoldTrading', '#PriceAction', '#Backtesting', '#BarReplay'];
  }
  if (/\b(btc|eth|crypto|bitcoin|ethereum)\b/.test(hay)) {
    return ['#BTCUSD', '#CryptoTrading', '#PriceAction', '#Backtesting', '#BarReplay'];
  }
  if (/\b(us100|nas100|nasdaq|us30|us500|indices|spx)\b/.test(hay)) {
    return ['#US100', '#NAS100', '#IndicesTrading', '#Backtesting', '#BarReplay'];
  }
  return ['#ForexTrading', '#EURUSD', '#PriceAction', '#Backtesting', '#BarReplay'];
}

function buildFallbackCopy(post) {
  const tags = getDefaultHashtags(post.category, post.title);
  const tagLine = tags.join(' ');
  return {
    facebook: {
      hook: post.title,
      body: post.excerpt || 'Fresh market breakdown, key price levels, and backtesting notes now live on BarReplay.',
      engagementQuestion: 'Which level are you watching on the next session?',
      cta: 'Read the full breakdown & key levels on BarReplay',
      hashtags: tags,
    },
    instagramCaption: `${post.title}\n\n${post.excerpt}\n\nRead the full chart breakdown at barreplay.online/blog\n\n${tagLine}`,
    xText: `${post.title}\n\nFull breakdown & key levels: ${post.url}\n\n${tags[0]} #BarReplay`.slice(0, 275),
  };
}

// ---------------------------------------------------------------------------
// Step 1: Load Target Blog Post (Latest Published or Specific Slug)
// ---------------------------------------------------------------------------
async function fetchTargetBlogPost() {
  if (TARGET_SLUG) {
    const blogUrl = `${BARREPLAY_API_URL}/blog/${encodeURIComponent(TARGET_SLUG)}`;
    const html = await withRetries('Fetch target blog HTML', async () => {
      const res = await fetchWithTimeout(blogUrl, {}, 15000);
      if (!res.ok) throw new Error(`HTTP ${res.status} loading ${blogUrl}`);
      return await res.text();
    }, 3, 2500);

    const titleM = html.match(/<meta\s+property="og:title"\s+content="([^"]+)"/i)
      || html.match(/<title>([^<]+)<\/title>/i);
    const descM = html.match(/<meta\s+property="og:description"\s+content="([^"]+)"/i);
    const imgM = html.match(/<meta\s+property="og:image"\s+content="([^"]+)"/i);

    return {
      slug: TARGET_SLUG,
      title: (titleM ? titleM[1] : TARGET_SLUG).replace(/\s*[—–-]\s*BarReplay(?:\s+Blog)?$/i, '').trim(),
      excerpt: descM ? descM[1].trim() : '',
      category: 'Market Analysis',
      url: blogUrl,
      imageUrl: imgM ? imgM[1].trim() : `${BARREPLAY_API_URL}/blog/img/${TARGET_SLUG}.png`,
    };
  }

  const configData = await withRetries('Fetch BarReplay /api/config', async () => {
    const res = await fetchWithTimeout(`${BARREPLAY_API_URL}/api/config`, {}, 15000);
    if (!res.ok) throw new Error(`HTTP ${res.status} loading /api/config`);
    return await res.json();
  }, 3, 2500);

  const recent = Array.isArray(configData?.recentPosts) ? configData.recentPosts : [];
  if (!recent.length) {
    throw new Error('No published blog posts found in /api/config.');
  }
  const latest = recent[0];
  const slug = String(latest.slug || '').trim();
  const blogUrl = `${BARREPLAY_API_URL}/blog/${encodeURIComponent(slug)}`;
  let imageUrl = `${BARREPLAY_API_URL}/blog/img/${slug}.png`;

  try {
    const pageRes = await fetchWithTimeout(blogUrl, {}, 12000);
    if (pageRes.ok) {
      const html = await pageRes.text();
      const imgM = html.match(/<meta\s+property="og:image"\s+content="([^"]+)"/i);
      if (imgM && imgM[1] && /^https?:\/\//i.test(imgM[1])) {
        imageUrl = imgM[1].trim();
      }
    }
  } catch {
    // Fallback to /blog/img/<slug>.png
  }

  return {
    slug,
    title: String(latest.title || slug).trim(),
    excerpt: String(latest.excerpt || '').trim(),
    category: String(latest.category || 'Market Analysis').trim(),
    url: blogUrl,
    imageUrl,
  };
}

// ---------------------------------------------------------------------------
// Step 2: Generate Platform-Specific Copy via Gemini (Multi-Model Fallback)
// ---------------------------------------------------------------------------
async function generateSocialCopy(post) {
  if (!GEMINI_API_KEY) {
    return { copy: buildFallbackCopy(post), modelUsed: 'template-fallback' };
  }

  const defaultTags = getDefaultHashtags(post.category, post.title);
  const customLine = CUSTOM_TOPIC ? `\nCUSTOM ANGLE: ${CUSTOM_TOPIC}\n` : '';
  const prompt = `You are a social media strategist for BarReplay (https://barreplay.online).
Write punchy, copyright-safe, high-retention social media posts promoting this article:

TITLE: ${post.title}
CATEGORY: ${post.category}
SUMMARY: ${post.excerpt}
ARTICLE URL: ${post.url}
${customLine}
RETURN ONLY VALID JSON:
{
  "facebook": {
    "hook": "1-2 line scroll-stopping opener",
    "body": "3-4 short scannable bullet points (no markdown links)",
    "engagementQuestion": "1 short question to invite comments",
    "cta": "Read the full breakdown & key levels on BarReplay",
    "hashtags": ${JSON.stringify(defaultTags)}
  },
  "instagramCaption": "Clean IG caption (under 1,800 chars) with short lines + 6-8 relevant hashtags",
  "xText": "Sharp X/Twitter post STRICTLY under 260 characters including the URL ${post.url} and 2 hashtags"
}`;

  let lastErr = null;
  for (const model of GEMINI_MODEL_CHAIN) {
    const attemptsPerModel = Math.min(2, MAX_RETRIES);
    for (let attempt = 1; attempt <= attemptsPerModel; attempt++) {
      try {
        const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`;
        const res = await fetchWithTimeout(
          endpoint,
          {
            method: 'POST',
            headers: {
              'Content-Type': 'application/json',
              'x-goog-api-key': GEMINI_API_KEY,
            },
            body: JSON.stringify({
              contents: [{ role: 'user', parts: [{ text: prompt }] }],
              generationConfig: {
                temperature: 0.7,
                maxOutputTokens: 2048,
                responseMimeType: 'application/json',
              },
            }),
          },
          90000
        );

        const rawText = await res.text();
        if (res.ok) {
          const data = JSON.parse(rawText);
          const outText = (data?.candidates?.[0]?.content?.parts || []).map((p) => p.text || '').join('\n').trim();
          if (!outText) throw new Error(`Gemini (${model}) returned empty social copy.`);
          const parsedCopy = extractJsonBlock(outText);
          if (model !== GEMINI_MODEL_CHAIN[0]) {
            console.log(`[social] Succeeded via fallback model: ${model}`);
          }
          return { copy: parsedCopy, modelUsed: model };
        }

        lastErr = new Error(`Gemini HTTP ${res.status} (${model}): ${rawText.slice(0, 300)}`);
        if (res.status === 503 || res.status === 429) {
          console.warn(`[social] ${model} returned HTTP ${res.status} (attempt ${attempt}/${attemptsPerModel}).`);
          if (attempt < attemptsPerModel) {
            await sleep(8000);
            continue;
          }
          console.warn(`[social] Switching from ${model} to next fallback model...`);
          break;
        }
        if (res.status === 404 || res.status === 400) {
          console.warn(`[social] ${model} unavailable (HTTP ${res.status}). Moving to next fallback model...`);
          break;
        }
        throw lastErr;
      } catch (err) {
        lastErr = err;
        const msg = err?.message || String(err);
        if (attempt < attemptsPerModel) {
          console.warn(`[retry] Gemini social (${model}) attempt ${attempt}/${attemptsPerModel} failed (${msg}). Retrying in 6s...`);
          await sleep(6000);
        } else {
          console.warn(`[social] ${model} exhausted (${msg}). Trying next fallback model...`);
        }
      }
    }
  }

  console.warn(`[social] All Gemini models unavailable (${lastErr?.message || 'unknown error'}). Using clean templated fallback copy so post still publishes.`);
  return { copy: buildFallbackCopy(post), modelUsed: 'template-fallback' };
}

// ---------------------------------------------------------------------------
// Step 3: Facebook Page Publisher (Photo + 1st Comment Link, with Retries)
// ---------------------------------------------------------------------------
async function publishFacebook(post, fb) {
  if (DRY_RUN) return { ok: true, skipped: true, reason: 'DRY_RUN=true' };
  if (!POST_TO_FACEBOOK) return { ok: true, skipped: true, reason: 'POST_TO_FACEBOOK=false' };
  if (!FB_PAGE_ID || !FB_PAGE_ACCESS_TOKEN) {
    return { ok: false, skipped: true, reason: 'Missing FB_PAGE_ID or FB_PAGE_ACCESS_TOKEN' };
  }

  const hashtags = Array.isArray(fb?.hashtags)
    ? fb.hashtags.join(' ')
    : getDefaultHashtags(post.category, post.title).join(' ');

  const caption = [
    fb?.hook || post.title,
    '',
    fb?.body || post.excerpt,
    '',
    fb?.engagementQuestion || 'What is your bias on this setup?',
    '',
    `${fb?.cta || 'Read the full breakdown & key levels on BarReplay'} (link in 1st comment 👇)`,
    '',
    hashtags,
  ].join('\n').trim();

  const postId = await withRetries('Facebook /photos publish', async () => {
    const usePhoto = Boolean(post.imageUrl && /^https?:\/\//i.test(post.imageUrl));
    const url = usePhoto
      ? `https://graph.facebook.com/${FB_GRAPH_VERSION}/${encodeURIComponent(FB_PAGE_ID)}/photos`
      : `https://graph.facebook.com/${FB_GRAPH_VERSION}/${encodeURIComponent(FB_PAGE_ID)}/feed`;

    const params = usePhoto
      ? new URLSearchParams({ url: post.imageUrl, caption, access_token: FB_PAGE_ACCESS_TOKEN })
      : new URLSearchParams({
          message: `${caption.replace(' (link in 1st comment 👇)', '')}\n\n${post.url}`,
          link: post.url,
          access_token: FB_PAGE_ACCESS_TOKEN,
        });

    const res = await fetchWithTimeout(url, { method: 'POST', body: params }, 25000);
    const data = await res.json();
    if (!res.ok || data.error) {
      throw new Error(`FB API error: ${JSON.stringify(data.error || data)}`);
    }
    return data.post_id || data.id;
  }, MAX_RETRIES, 4000);

  if (postId && post.imageUrl) {
    await withRetries('Facebook 1st comment link', async () => {
      const commentParams = new URLSearchParams({
        message: `Full chart levels, structure & backtest breakdown: ${post.url}`,
        access_token: FB_PAGE_ACCESS_TOKEN,
      });
      const res = await fetchWithTimeout(
        `https://graph.facebook.com/${FB_GRAPH_VERSION}/${encodeURIComponent(postId)}/comments`,
        { method: 'POST', body: commentParams },
        20000
      );
      const data = await res.json();
      if (!res.ok || data.error) {
        throw new Error(`FB comment error: ${JSON.stringify(data.error || data)}`);
      }
    }, 2, 3000).catch((err) => console.warn(`[fb-comment-warn] ${err.message}`));
  }

  return { ok: true, postId };
}

// ---------------------------------------------------------------------------
// Step 4: Instagram Publisher (Graph API Container + Publish, with Retries)
// ---------------------------------------------------------------------------
async function publishInstagram(post, igCaption) {
  if (DRY_RUN) return { ok: true, skipped: true, reason: 'DRY_RUN=true' };
  if (!IG_BUSINESS_ACCOUNT_ID || !IG_ACCESS_TOKEN) {
    return { ok: true, skipped: true, reason: 'IG secrets not configured' };
  }
  if (!post.imageUrl || !/^https?:\/\//i.test(post.imageUrl)) {
    return { ok: false, skipped: true, reason: 'Missing public image URL for IG' };
  }

  const creationId = await withRetries('Instagram create media container', async () => {
    const params = new URLSearchParams({
      image_url: post.imageUrl,
      caption: igCaption,
      access_token: IG_ACCESS_TOKEN,
    });
    const res = await fetchWithTimeout(
      `https://graph.facebook.com/${FB_GRAPH_VERSION}/${encodeURIComponent(IG_BUSINESS_ACCOUNT_ID)}/media`,
      { method: 'POST', body: params },
      25000
    );
    const data = await res.json();
    if (!res.ok || data.error || !data.id) {
      throw new Error(`IG container error: ${JSON.stringify(data.error || data)}`);
    }
    return data.id;
  }, MAX_RETRIES, 4000);

  const igPostId = await withRetries('Instagram publish media', async () => {
    const params = new URLSearchParams({
      creation_id: creationId,
      access_token: IG_ACCESS_TOKEN,
    });
    const res = await fetchWithTimeout(
      `https://graph.facebook.com/${FB_GRAPH_VERSION}/${encodeURIComponent(IG_BUSINESS_ACCOUNT_ID)}/media_publish`,
      { method: 'POST', body: params },
      25000
    );
    const data = await res.json();
    if (!res.ok || data.error || !data.id) {
      throw new Error(`IG publish error: ${JSON.stringify(data.error || data)}`);
    }
    return data.id;
  }, MAX_RETRIES, 4000);

  return { ok: true, postId: igPostId };
}

// ---------------------------------------------------------------------------
// Step 5: X / Twitter API v2 Publisher (OAuth 1.0a, with Retries)
// ---------------------------------------------------------------------------
function rfc3986Encode(str) {
  return encodeURIComponent(String(str)).replace(/[!'()*]/g, (c) => `%${c.charCodeAt(0).toString(16).toUpperCase()}`);
}

function buildXOAuthHeader(method, url) {
  const oauthParams = {
    oauth_consumer_key: X_API_KEY,
    oauth_nonce: crypto.randomBytes(16).toString('hex'),
    oauth_signature_method: 'HMAC-SHA1',
    oauth_timestamp: String(Math.floor(Date.now() / 1000)),
    oauth_token: X_ACCESS_TOKEN,
    oauth_version: '1.0',
  };
  const paramStr = Object.keys(oauthParams)
    .sort()
    .map((k) => `${rfc3986Encode(k)}=${rfc3986Encode(oauthParams[k])}`)
    .join('&');
  const baseStr = `${method.toUpperCase()}&${rfc3986Encode(url)}&${rfc3986Encode(paramStr)}`;
  const signingKey = `${rfc3986Encode(X_API_SECRET)}&${rfc3986Encode(X_ACCESS_TOKEN_SECRET)}`;
  oauthParams.oauth_signature = crypto.createHmac('sha1', signingKey).update(baseStr).digest('base64');

  return `OAuth ${Object.keys(oauthParams)
    .sort()
    .map((k) => `${rfc3986Encode(k)}="${rfc3986Encode(oauthParams[k])}"`)
    .join(', ')}`;
}

async function publishX(post, xText) {
  if (DRY_RUN) return { ok: true, skipped: true, reason: 'DRY_RUN=true' };
  if (!X_API_KEY || !X_API_SECRET || !X_ACCESS_TOKEN || !X_ACCESS_TOKEN_SECRET) {
    return { ok: true, skipped: true, reason: 'X API secrets not configured' };
  }

  const endpoint = 'https://api.x.com/2/tweets';
  const text = String(xText || `${post.title}\n${post.url}`).slice(0, 280);

  const tweetId = await withRetries('X API v2 tweet publish', async () => {
    const authHeader = buildXOAuthHeader('POST', endpoint);
    const res = await fetchWithTimeout(
      endpoint,
      {
        method: 'POST',
        headers: {
          Authorization: authHeader,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ text }),
      },
      20000
    );
    const data = await res.json();
    if (!res.ok || !data?.data?.id) {
      throw new Error(`X API HTTP ${res.status}: ${JSON.stringify(data)}`);
    }
    return data.data.id;
  }, MAX_RETRIES, 4000);

  return { ok: true, postId: tweetId };
}

// ---------------------------------------------------------------------------
// Main Runner
// ---------------------------------------------------------------------------
async function main() {
  const todayIso = new Date().toISOString().slice(0, 10);
  console.log(`[social] Starting Social Media Autopilot (${todayIso} | channel=${SOCIAL_CHANNEL} | slug=${TARGET_SLUG || 'latest'} | dryRun=${DRY_RUN} | models=${GEMINI_MODEL_CHAIN.join(' -> ')})`);

  const post = await fetchTargetBlogPost();
  console.log(`[social] Target article: "${post.title}" (${post.url})`);

  const { copy, modelUsed } = await generateSocialCopy(post);
  const runAll = SOCIAL_CHANNEL === 'all';
  const results = [];

  if (runAll || SOCIAL_CHANNEL === 'facebook') {
    const fb = await publishFacebook(post, copy.facebook).catch((e) => ({ ok: false, error: e.message }));
    results.push({ platform: 'Facebook', status: fb.skipped ? `Skipped (${fb.reason})` : (fb.ok ? `Posted (${fb.postId})` : `Failed: ${fb.error}`) });
  }
  if (runAll || SOCIAL_CHANNEL === 'instagram') {
    const ig = await publishInstagram(post, copy.instagramCaption).catch((e) => ({ ok: false, error: e.message }));
    results.push({ platform: 'Instagram', status: ig.skipped ? `Skipped (${ig.reason})` : (ig.ok ? `Posted (${ig.postId})` : `Failed: ${ig.error}`) });
  }
  if (runAll || SOCIAL_CHANNEL === 'x') {
    const x = await publishX(post, copy.xText).catch((e) => ({ ok: false, error: e.message }));
    results.push({ platform: 'X', status: x.skipped ? `Skipped (${x.reason})` : (x.ok ? `Posted (${x.postId})` : `Failed: ${x.error}`) });
  }

  console.table(results);

  const summaryPath = process.env.GITHUB_STEP_SUMMARY;
  if (summaryPath) {
    const md = [
      `## BarReplay Social Media Autopilot (${todayIso})`,
      `- **Post:** [${post.title}](${post.url})`,
      `- **Model Used:** \`${modelUsed}\` | **Channel:** \`${SOCIAL_CHANNEL}\` | **Dry Run:** \`${DRY_RUN}\``,
      '',
      '| Platform | Result |',
      '| :--- | :--- |',
      ...results.map((r) => `| ${r.platform} | ${r.status} |`),
      '',
    ].join('\n');
    fs.appendFileSync(summaryPath, md, 'utf-8');
  }

  if (results.some((r) => r.status.startsWith('Failed:')) && !DRY_RUN) {
    process.exitCode = 1;
  }
}

main().catch((err) => {
  console.error('[social-fatal]', err);
  process.exit(1);
});
