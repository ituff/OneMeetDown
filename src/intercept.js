// MAIN-world page interceptor for OneMeetDown
// Captures SharePoint / Teams Stream API tokens, transcript metadata,
// videomanifest URLs, g_fileInfo context, and oneDrive.transcode AES keys.
// Supports both International (*.sharepoint.com, teams.microsoft.com, teams.cloud.microsoft)
// and 21Vianet / China (*.sharepoint.cn, teams.microsoftonline.cn, teams.microsoft.cn).
(function() {
  'use strict';

  if (window.__omdInterceptInstalled) return;
  window.__omdInterceptInstalled = true;

  const originalFetch = window.fetch;

  function isSharePointUrl(url) {
    return typeof url === 'string' && /sharepoint\.(?:com|cn)(?:\.mcas\.ms)?/i.test(url);
  }

  function resolveUrlString(input) {
    if (typeof input === 'string') return input;
    if (input && typeof input === 'object' && typeof input.url === 'string') return input.url;
    return null;
  }

  // Case-insensitive header extraction across Request, Headers, array, and plain object shapes
  function extractHeader(args, headerName) {
    const key = headerName.toLowerCase();
    try {
      if (args[0] && typeof args[0] === 'object' && args[0].headers && typeof args[0].headers.get === 'function') {
        const v = args[0].headers.get(key);
        if (v) return v;
      }
      const init = args[1];
      if (!init || !init.headers) return null;
      const h = init.headers;
      if (typeof Headers !== 'undefined' && h instanceof Headers) return h.get(key);
      if (Array.isArray(h)) {
        const entry = h.find(p => Array.isArray(p) && p[0] && String(p[0]).toLowerCase() === key);
        return entry ? entry[1] : null;
      }
      if (typeof h === 'object') {
        for (const k of Object.keys(h)) {
          if (k.toLowerCase() === key) return h[k];
        }
      }
    } catch (_) { /* best-effort capture */ }
    return null;
  }

  function extractSpopActoken(args) {
    return extractHeader(args, 'x-spopactoken');
  }

  function extractAuthorization(args) {
    return extractHeader(args, 'authorization');
  }

  function parseSharePointItemPath(pathname) {
    // Supports /personal/<user>, /sites/<site>, /teams/<team>, and root sites
    const m = pathname.match(/^((?:\/(?:personal|sites|teams)\/[^/]+)?)\/_api\/v[0-9.]+\/drives\/([^/]+)\/items\/([^/?]+)/i);
    if (!m) return null;
    return {
      sitePath: m[1] || '',
      driveId: m[2],
      itemId: m[3]
    };
  }

  window.fetch = async function(...args) {
    const response = await originalFetch.apply(this, args);
    const url = resolveUrlString(args[0]);

    // Capture SharePoint Stream API bearer token on both Global (.com) and 21Vianet (.cn)
    if (url && /\/_api\/v[0-9.]+\//i.test(url) && isSharePointUrl(url)) {
      const auth = extractAuthorization(args);
      if (auth && /^Bearer\s+/i.test(auth)) {
        window.postMessage({ type: 'OMD_SP_API_BEARER', authorization: auth }, '*');
      }
    }

    // Intercept transcript metadata JSON responses (exclude raw VTT /content and protobuf /cdnmedia/)
    if (url &&
        /transcripts/i.test(url) &&
        !/\/content(?:\?|$)/i.test(url) &&
        !/\/cdnmedia\//i.test(url)) {
      try {
        const clone = response.clone();
        clone.json().then(data => {
          if (!data) return;

          let transcript = null;
          let allTranscripts = [];

          if (data.media && Array.isArray(data.media.transcripts) && data.media.transcripts.length > 0) {
            allTranscripts = data.media.transcripts.filter(t => t && t.temporaryDownloadUrl);
            transcript = allTranscripts.find(t => t.isDefault) || allTranscripts[0] || null;
          } else if (Array.isArray(data.value) && data.value.length > 0 && data.value.some(t => t && t.temporaryDownloadUrl)) {
            allTranscripts = data.value.filter(t => t && t.temporaryDownloadUrl);
            transcript = allTranscripts.find(t => t.isDefault) || allTranscripts[0] || null;
          } else if (data.temporaryDownloadUrl) {
            transcript = data;
            allTranscripts = [data];
          }

          if (transcript && transcript.temporaryDownloadUrl) {
            window.postMessage({
              type: 'OMD_TRANSCRIPT_METADATA',
              temporaryDownloadUrl: transcript.temporaryDownloadUrl,
              displayName: transcript.displayName || '',
              languageTag: transcript.languageTag || '',
              transcripts: allTranscripts.map(t => ({
                temporaryDownloadUrl: t.temporaryDownloadUrl,
                displayName: t.displayName || '',
                languageTag: t.languageTag || '',
                isDefault: !!t.isDefault
              }))
            }, '*');
          }
        }).catch(() => { /* non-JSON transcript response */ });
      } catch (_) { /* ignore clone errors */ }
    }

    // Detect DASH videomanifest URLs (both Global .svc.ms and 21Vianet media CDNs)
    if (url && /videomanifest/i.test(url) && !/tempauth/i.test(url)) {
      let manifestUrl = url;
      const dashIndex = manifestUrl.indexOf('index&format=dash');
      if (dashIndex !== -1) {
        manifestUrl = manifestUrl.substring(0, dashIndex + 'index&format=dash'.length);
      }
      const spopactoken = extractSpopActoken(args);
      console.debug('[OneMeetDown] Detected videomanifest URL:', manifestUrl,
        spopactoken ? '(with x-spopactoken)' : '(no token)');
      window.postMessage({
        type: 'OMD_VIDEO_MANIFEST_URL',
        manifestUrl: manifestUrl,
        spopactoken: spopactoken
      }, '*');
    }

    return response;
  };

  // Fallback & proactive context extraction from page globals (g_fileInfo & g_streamBootstrapContent)
  function extractManifestFromFileInfo() {
    if (typeof window.g_fileInfo === 'undefined' || !window.g_fileInfo) return null;

    const transformUrl = window.g_fileInfo['.transformUrl'] || window.g_fileInfo['.providerCdnTransformUrl'];
    if (!transformUrl) return null;

    try {
      const urlObj = new URL(transformUrl);
      urlObj.pathname = urlObj.pathname.replace(/\/transform\/.*$/, '/transform/videomanifest');
      urlObj.searchParams.set('part', 'index');
      urlObj.searchParams.set('format', 'dash');
      return urlObj.toString();
    } catch (e) {
      console.debug('[OneMeetDown] Error constructing manifest URL from g_fileInfo:', e);
      return null;
    }
  }

  function tryPostManifest() {
    const manifestUrl = extractManifestFromFileInfo();
    if (!manifestUrl) return false;
    if (/tempauth/i.test(manifestUrl)) {
      return false;
    }
    window.postMessage({
      type: 'OMD_VIDEO_MANIFEST_URL',
      manifestUrl: manifestUrl
    }, '*');
    return true;
  }

  let transcriptContextPosted = false;
  function tryPostTranscriptContext() {
    if (transcriptContextPosted) return true;
    const g = window.g_fileInfo;
    const spItemUrl = g && g['.spItemUrl'];
    if (!spItemUrl) return false;
    try {
      const u = new URL(spItemUrl);
      const parsed = parseSharePointItemPath(u.pathname);
      if (!parsed) return false;

      const fileName = g.displayName ||
        (g.name ? g.name.replace(/\.[^.]+$/, '') : null) ||
        g.title || null;

      window.postMessage({
        type: 'OMD_TRANSCRIPT_CONTEXT',
        sitePath: parsed.sitePath,
        driveId: parsed.driveId,
        itemId: parsed.itemId,
        hasTranscripts: g.hasTranscripts,
        fileName: fileName
      }, '*');
      transcriptContextPosted = true;
      return true;
    } catch (e) {
      console.debug('[OneMeetDown] Error parsing g_fileInfo .spItemUrl:', e);
      return false;
    }
  }

  // Relay AES-128-CBC key + IV for oneDrive.transcode delivery
  let decryptionKeyPosted = false;
  function tryPostDecryptionKey() {
    if (decryptionKeyPosted) return true;
    try {
      const dc = window.g_streamBootstrapContent && window.g_streamBootstrapContent.dashConfig;
      const ck = dc && dc.cdnDecryptionKey;
      if (!ck || ck.valid === false) return false;
      const kb = ck.keyBuffer;
      const iv = ck.iv;
      if (!(kb && kb.length === 16 && iv && iv.length === 16)) return false;

      window.postMessage({
        type: 'OMD_TRANSCODE_DECRYPTION_KEY',
        keyBytes: Array.from(kb),
        iv: Array.from(iv),
        keyId: ck.keyId || null
      }, '*');
      decryptionKeyPosted = true;
      return true;
    } catch (_) {
      return false;
    }
  }

  function tryPostAll() {
    tryPostDecryptionKey();
    return Boolean(tryPostManifest() & tryPostTranscriptContext());
  }

  // Poll for decryption key as playback bootstraps
  (function pollDecryptionKey() {
    if (tryPostDecryptionKey()) return;
    let tries = 0;
    const iv = setInterval(() => {
      if (tryPostDecryptionKey() || ++tries >= 60) clearInterval(iv);
    }, 1000);
  })();

  if (!tryPostAll()) {
    const originalOnLoad = window.OnLoadVideoFileInfo;
    window.OnLoadVideoFileInfo = function() {
      if (originalOnLoad) originalOnLoad.apply(this, arguments);
      tryPostAll();
    };
    window.addEventListener('load', () => {
      setTimeout(tryPostAll, 1000);
    });
  }

  // Re-post context on demand when content.js attaches later
  window.addEventListener('message', (event) => {
    if (event.source !== window) return;
    if (event.data && event.data.type === 'OMD_REQUEST_CONTEXT') {
      transcriptContextPosted = false;
      decryptionKeyPosted = false;
      tryPostTranscriptContext();
      tryPostManifest();
      tryPostDecryptionKey();
    }
  });
})();
