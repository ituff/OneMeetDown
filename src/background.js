// Background Service Worker (MV3) for OneMeetDown
// Proxies free Bing / Microsoft Edge translation API requests for content scripts
// (content scripts cannot make cross-origin requests to Bing/Edge directly under MV3 CORS rules).
// Privacy: never accesses SharePoint/Teams cookies or credentials.

'use strict';

const EDGE_TRANSLATE_URL = 'https://edge.microsoft.com/translate/translatetext';
const BING_TRANSLATOR_HOSTS = ['https://www.bing.com', 'https://cn.bing.com'];

let bingSessionCache = null; // { host, ig, iid, key, token, expiresAt, counter }

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

function isRetriable(status) {
  return status === 408 || status === 429 || (status >= 500 && status <= 599);
}

// Normalize language codes for Edge/Bing APIs
function normalizeEdgeLang(code, isFrom) {
  if (!code || code === 'auto' || code === 'auto-detect') return '';
  if (code === 'zh-CN' || code === 'zh_CN') return 'zh-Hans';
  if (code === 'zh-TW' || code === 'zh_TW') return 'zh-Hant';
  return code;
}

function normalizeBingWebLang(code, isFrom) {
  if (!code || code === 'auto' || code === 'auto-detect') {
    return isFrom ? 'auto-detect' : 'en';
  }
  if (code === 'zh-CN' || code === 'zh_CN') return 'zh-Hans';
  if (code === 'zh-TW' || code === 'zh_TW') return 'zh-Hant';
  return code;
}

async function fetchWithRetry(url, init, maxAttempts = 3) {
  let attempt = 0;
  let lastError = null;
  while (attempt < maxAttempts) {
    attempt++;
    try {
      const resp = await fetch(url, init);
      if (isRetriable(resp.status) && attempt < maxAttempts) {
        const retryAfter = parseInt(resp.headers.get('Retry-After'), 10);
        const delayMs = Number.isFinite(retryAfter) && retryAfter > 0
          ? Math.min(retryAfter * 1000, 10000)
          : Math.min(800 * Math.pow(2, attempt - 1), 6000);
        await sleep(delayMs);
        continue;
      }
      return resp;
    } catch (err) {
      lastError = err;
      if (attempt < maxAttempts) {
        await sleep(Math.min(800 * Math.pow(2, attempt - 1), 6000));
      }
    }
  }
  throw lastError || new Error('Network request failed');
}

// Primary engine: Microsoft Edge / Bing free batch translation endpoint
async function translateViaEdge(texts, from, to) {
  const fromParam = normalizeEdgeLang(from, true);
  const toParam = normalizeEdgeLang(to, false);
  const url = `${EDGE_TRANSLATE_URL}?from=${encodeURIComponent(fromParam)}&to=${encodeURIComponent(toParam)}`;

  const resp = await fetchWithRetry(url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json; charset=utf-8'
    },
    body: JSON.stringify(texts)
  });

  if (!resp.ok) {
    throw new Error(`Edge Translate HTTP ${resp.status}`);
  }

  const data = await resp.json();
  if (!Array.isArray(data) || data.length !== texts.length) {
    throw new Error('Unexpected Edge Translate response shape');
  }

  let detectedLanguage = null;
  const translations = data.map((item, idx) => {
    if (!detectedLanguage && item && item.detectedLanguage && item.detectedLanguage.language) {
      detectedLanguage = item.detectedLanguage.language;
    }
    const tr = item && Array.isArray(item.translations) && item.translations[0];
    return tr && typeof tr.text === 'string' ? tr.text : texts[idx];
  });

  return { translations, detectedLanguage, engine: 'edge' };
}

// Fallback engine: Bing Web Translator (www.bing.com/ttranslatev3)
async function getBingWebSession(forceRefresh = false) {
  if (!forceRefresh && bingSessionCache && Date.now() < bingSessionCache.expiresAt) {
    return bingSessionCache;
  }

  let lastErr = null;
  for (const host of BING_TRANSLATOR_HOSTS) {
    try {
      const resp = await fetch(`${host}/translator`, {
        method: 'GET',
        credentials: 'include'
      });
      if (!resp.ok) {
        lastErr = new Error(`Bing page HTTP ${resp.status} (${host})`);
        continue;
      }
      const html = await resp.text();
      const igMatch = html.match(/IG:"([^"]+)"/);
      const helperMatch = html.match(/params_AbusePreventionHelper\s*=\s*\[(\d+),"([^"]+)",(\d+)\]/);
      const iidMatch = html.match(/data-iid="([^"]+)"/);

      if (!igMatch || !helperMatch) {
        lastErr = new Error(`Could not extract Bing token from ${host}`);
        continue;
      }

      const finalOrigin = (() => {
        try { return new URL(resp.url).origin; } catch (_) { return host; }
      })();

      const expiryMs = parseInt(helperMatch[3], 10) || 1800000;
      bingSessionCache = {
        host: finalOrigin,
        ig: igMatch[1],
        iid: iidMatch ? iidMatch[1] : 'translator.5023',
        key: helperMatch[1],
        token: helperMatch[2],
        expiresAt: Date.now() + Math.min(Math.floor(expiryMs * 0.8), 25 * 60 * 1000),
        counter: 1
      };
      return bingSessionCache;
    } catch (e) {
      lastErr = e;
    }
  }
  throw lastErr || new Error('Unable to initialize Bing Web Translator session');
}

async function translateSingleViaBingWeb(text, from, to, allowRetryAuth = true) {
  const session = await getBingWebSession(false);
  const fromLang = normalizeBingWebLang(from, true);
  const toLang = normalizeBingWebLang(to, false);
  const endpoint = `${session.host}/ttranslatev3?isVertical=1&IG=${encodeURIComponent(session.ig)}&IID=${encodeURIComponent(session.iid)}.${session.counter++}`;

  const body = new URLSearchParams({
    fromLang,
    to: toLang,
    text,
    token: session.token,
    key: session.key
  });

  const resp = await fetchWithRetry(endpoint, {
    method: 'POST',
    credentials: 'include',
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8'
    },
    body: body.toString()
  });

  if (!resp.ok) {
    if (allowRetryAuth && (resp.status === 401 || resp.status === 403)) {
      await getBingWebSession(true);
      return translateSingleViaBingWeb(text, from, to, false);
    }
    throw new Error(`Bing ttranslatev3 HTTP ${resp.status}`);
  }

  const data = await resp.json();
  if (data && data.statusCode && data.statusCode >= 400) {
    if (allowRetryAuth && (data.statusCode === 401 || data.statusCode === 403 || data.statusCode === 429)) {
      await getBingWebSession(true);
      return translateSingleViaBingWeb(text, from, to, false);
    }
    throw new Error(`Bing API error ${data.statusCode}`);
  }

  const first = Array.isArray(data) ? data[0] : null;
  const translated = first && Array.isArray(first.translations) && first.translations[0]
    ? first.translations[0].text
    : null;
  if (typeof translated !== 'string') {
    throw new Error('Unexpected Bing ttranslatev3 response');
  }
  const detectedLanguage = first && first.detectedLanguage ? first.detectedLanguage.language : null;
  return { text: translated, detectedLanguage };
}

async function translateViaBingWeb(texts, from, to) {
  // Join small groups with a rare marker to minimize round-trips; fall back to per-item if split count differs
  const MARKER = '\n|||OMD_SEG|||\n';
  const joined = texts.join(MARKER);
  if (texts.length > 1 && joined.length <= 950) {
    try {
      const res = await translateSingleViaBingWeb(joined, from, to);
      const parts = res.text.split(/\s*\|\|\|\s*OMD_SEG\s*\|\|\|\s*/);
      if (parts.length === texts.length) {
        return {
          translations: parts.map(p => p.trim()),
          detectedLanguage: res.detectedLanguage,
          engine: 'bing-web'
        };
      }
    } catch (_) {
      // Fall through to per-item translation
    }
  }

  const translations = [];
  let detectedLanguage = null;
  for (const t of texts) {
    const res = await translateSingleViaBingWeb(t, from, to);
    translations.push(res.text);
    if (!detectedLanguage && res.detectedLanguage) detectedLanguage = res.detectedLanguage;
  }
  return { translations, detectedLanguage, engine: 'bing-web' };
}

async function translateBatch(texts, from, to) {
  if (!Array.isArray(texts) || texts.length === 0) {
    return { translations: [], detectedLanguage: null, engine: 'none' };
  }
  try {
    return await translateViaEdge(texts, from, to);
  } catch (edgeErr) {
    console.warn('[OneMeetDown] Edge Translate failed, trying Bing Web fallback:', edgeErr && edgeErr.message);
    try {
      return await translateViaBingWeb(texts, from, to);
    } catch (bingErr) {
      throw new Error(`${edgeErr.message}; fallback: ${bingErr.message}`);
    }
  }
}

// Per-tab auto-activation state (zero extra permissions required).
// Content scripts ONLY run on whitelisted International & 21Vianet Teams/SharePoint domains,
// and report whether the current tab is an active video/recording viewer so we can display
// a clear per-tab toolbar badge while staying completely dormant on all other websites.
const tabStates = new Map();

function updateTabBadge(tabId, state) {
  if (typeof tabId !== 'number' || !chrome.action) return;
  try {
    if (state && state.isVideoPage) {
      const text = state.env === '21vianet' ? 'CN' : 'GL';
      const ready = !!(state.hasVideo || state.hasTranscript);
      const color = ready ? '#10b981' : (state.env === '21vianet' ? '#0078d4' : '#5b67e0');
      chrome.action.setBadgeText({ tabId, text });
      chrome.action.setBadgeBackgroundColor({ tabId, color });
      if (typeof chrome.action.setBadgeTextColor === 'function') {
        chrome.action.setBadgeTextColor({ tabId, color: '#ffffff' });
      }
    } else {
      chrome.action.setBadgeText({ tabId, text: '' });
    }
  } catch (_) { /* ignore closed tab races */ }
}

if (chrome.tabs && chrome.tabs.onRemoved) {
  chrome.tabs.onRemoved.addListener((tabId) => {
    tabStates.delete(tabId);
  });
}

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (!message) return false;

  if (message.type === 'OMD_PAGE_STATUS') {
    const tabId = sender && sender.tab && sender.tab.id;
    if (typeof tabId === 'number') {
      const prev = tabStates.get(tabId) || {};
      // In multi-frame Teams pages (top shell + SharePoint stream iframe), never let a
      // non-video shell frame overwrite an active video sub-frame on the same tab.
      const isTopFrame = sender.frameId === 0;
      const merged = (prev.isVideoPage && !message.isVideoPage && isTopFrame)
        ? prev
        : {
            isVideoPage: !!message.isVideoPage,
            env: message.env || 'global',
            hasVideo: !!message.hasVideo,
            hasTranscript: !!message.hasTranscript,
            updatedAt: Date.now()
          };
      tabStates.set(tabId, merged);
      updateTabBadge(tabId, merged);
    }
    sendResponse({ ok: true });
    return false;
  }

  if (message.type === 'OMD_GET_TAB_STATUS') {
    const tabId = message.tabId;
    sendResponse({ ok: true, state: typeof tabId === 'number' ? (tabStates.get(tabId) || null) : null });
    return false;
  }

  if (message.type !== 'OMD_BING_TRANSLATE') return false;

  const { texts, from, to } = message;
  translateBatch(texts, from || '', to || 'en')
    .then(result => sendResponse({ ok: true, ...result }))
    .catch(err => sendResponse({ ok: false, error: err && err.message ? err.message : String(err) }));

  // Keep message channel open for async response
  return true;
});
