// Content script for OneMeetDown
// Runs on International & 21Vianet (China) Microsoft Teams / SharePoint / Stream pages.
// Provides:
//   - Video recording download (legacy DASH videomanifest + modern oneDrive.transcode + AES-128-CBC decrypt + off-thread MP4 muxing)
//   - Transcript/subtitle download (WebVTT, SRT, Grouped Text, RAW JSON)
//   - Free Bing subtitle translation (translated-only or bilingual) for both subtitle files and embedded MP4 tracks
//   - Full i18n (zh_CN, en, ja, de) with runtime language switching
(function() {
  'use strict';

  const I18N = window.OMD_I18N;
  const TRANSLATOR = window.OMD_TRANSLATOR;
  const t = (key, subs) => (I18N ? I18N.t(key, subs) : key);

  // ============================================================================
  // Module State
  // ============================================================================
  let transcriptUrl = null;
  let transcriptData = null; // Raw MS Stream JSON string
  let selectedFormat = 'vtt'; // 'vtt' | 'srt' | 'vtt-grouped' | 'json'
  let videoManifestUrl = null;
  let videoSpopActoken = null;
  let spApiBearer = null;
  let gFileTranscriptContext = null; // { driveId, itemId, sitePath, hasTranscripts, fileName }
  let transcodeSession = null;
  let transcodeDecryptKey = null;

  let videoDownloadConcurrency = 4;
  const VIDEO_CONCURRENCY_OPTIONS = [1, 2, 4, 8, 16];
  let videoSubtitles = false;
  let videoSubtitlesMode = 'original'; // 'original' | 'translated' | 'bilingual'
  let videoSubtitlesTargetLang = null; // defaults to defaultTargetLang / UI lang

  let defaultTargetLang = null;
  let translateEnabled = false;
  let translateSourceLang = 'auto';
  let translateTargetLang = null;
  let translateOutputMode = 'bilingual-orig-top'; // 'translated' | 'bilingual-orig-top' | 'bilingual-trans-top'

  let filenameSuffixOverrides = {};
  const transcriptOptions = { vttSpeakerNames: false, groupedTimestamps: false };

  const PROJECT_AUTHOR = 'ituff';
  const PROJECT_GITHUB_URL = 'https://github.com/ituff/OneMeetDown';
  const GITHUB_SVG = '<svg viewBox="0 0 16 16" aria-hidden="true"><path d="M8 0C3.58 0 0 3.58 0 8c0 3.54 2.29 6.53 5.47 7.59.4.07.55-.17.55-.38 0-.19-.01-.82-.01-1.49-2.01.37-2.53-.49-2.69-.94-.09-.23-.48-.94-.82-1.13-.28-.15-.68-.52-.01-.53.63-.01 1.08.58 1.23.82.72 1.21 1.87.87 2.33.66.07-.52.28-.87.51-1.07-1.78-.2-3.64-.89-3.64-3.95 0-.87.31-1.59.82-2.15-.08-.2-.36-1.02.08-2.12 0 0 .67-.21 2.2.82.64-.18 1.32-.27 2-.27.68 0 1.36.09 2 .27 1.53-1.04 2.2-.82 2.2-.82.44 1.1.16 1.92.08 2.12.51.56.82 1.27.82 2.15 0 3.07-1.87 3.75-3.65 3.95.29.25.54.73.54 1.48 0 1.07-.01 1.93-.01 2.2 0 .21.15.46.55.38A8.013 8.013 0 0 0 16 8c0-4.42-3.58-8-8-8Z"/></svg>';

  const DL_SVG = '<svg viewBox="0 0 16 16" aria-hidden="true"><path d="M8 1.5a.75.75 0 0 1 .75.75v6.69l1.97-1.97a.75.75 0 1 1 1.06 1.06l-3.25 3.25a.75.75 0 0 1-1.06 0L4.22 8.03a.75.75 0 1 1 1.06-1.06l1.97 1.97V2.25A.75.75 0 0 1 8 1.5Z M2.75 12a.75.75 0 0 1 .75.75v.75c0 .14.11.25.25.25h8.5a.25.25 0 0 0 .25-.25v-.75a.75.75 0 0 1 1.5 0v.75A1.75 1.75 0 0 1 12.25 15h-8.5A1.75 1.75 0 0 1 2 13.5v-.75a.75.75 0 0 1 .75-.75Z"/></svg>';

  const MENU_ICONS = {
    video: '<svg viewBox="0 0 16 16" aria-hidden="true"><rect x="1.5" y="4" width="9" height="8" rx="1.5"/><path d="m10.5 7 4-2.5v7l-4-2.5"/></svg>',
    audio: '<svg viewBox="0 0 16 16" aria-hidden="true"><path d="M6 12V3.5l7.5-1.5V11"/><circle cx="4.25" cy="12" r="1.75"/><circle cx="11.75" cy="11" r="1.75"/></svg>',
    transcript: '<svg viewBox="0 0 16 16" aria-hidden="true"><path d="M2.5 4h11M2.5 7.5h11M2.5 11h7"/></svg>'
  };
  const CHEVRON_SVG = '<svg viewBox="0 0 10 10" aria-hidden="true"><path d="M2 3.5 5 6.5 8 3.5"/></svg>';

  // ============================================================================
  // Environment Detection (Global vs 21Vianet China)
  // ============================================================================
  function is21VianetHost(hostname) {
    return /(?:^|\.)(?:sharepoint\.cn|sharepoint\.cn\.mcas\.ms|teams\.microsoftonline\.cn|teams\.microsoft\.cn|chinacloudapi\.cn|officewebapps\.cn|sovcloud\.cn)$/i.test(hostname || '');
  }

  function needsSpopActoken(targetUrl) {
    if (!videoSpopActoken || !targetUrl) return false;
    try {
      const target = new URL(targetUrl);
      if (/(?:^|\.)(?:svc\.ms|svc\.ms\.cn|chinacloudapi\.cn|officewebapps\.cn|sovcloud\.cn|sovcloud-usercontent\.cn)$/i.test(target.hostname)) {
        return true;
      }
      if (videoManifestUrl) {
        const mUrl = new URL(videoManifestUrl);
        if (target.origin === mUrl.origin && target.origin !== window.location.origin) {
          return true;
        }
      }
    } catch (_) { /* ignore */ }
    return false;
  }

  function mediaCdnFetchInit(targetUrl, extra) {
    const init = Object.assign({}, extra || {});
    if (needsSpopActoken(targetUrl)) {
      init.headers = Object.assign({}, init.headers || {}, {
        'x-spopactoken': videoSpopActoken
      });
    }
    return init;
  }

  function rewriteMcasTranscriptUrl(jsonUrl, currentHostname) {
    try {
      const host = currentHostname || window.location.hostname;
      const parsed = new URL(jsonUrl);
      if (host.endsWith('.sharepoint.com.mcas.ms') && parsed.hostname.endsWith('.sharepoint.com')) {
        parsed.hostname = `${parsed.hostname}.mcas.ms`;
        return parsed.href;
      }
      if (host.endsWith('.sharepoint.cn.mcas.ms') && parsed.hostname.endsWith('.sharepoint.cn')) {
        parsed.hostname = `${parsed.hostname}.mcas.ms`;
        return parsed.href;
      }
    } catch (_) { /* ignore */ }
    return jsonUrl;
  }

  function isLikelyVideoPage(locObj, isSubFrame) {
    const loc = locObj || window.location;
    const inSubFrame = typeof isSubFrame === 'boolean' ? isSubFrame : (window !== window.top);
    const path = (loc.pathname || '').toLowerCase();
    const search = (loc.search || '').toLowerCase();
    const hostname = (loc.hostname || '').toLowerCase();

    if (path.includes('/stream.aspx')) return true;
    if (path.includes('/embed.aspx') && /\.(mp4|m4v|mov|webm|avi|mkv)/i.test(search)) return true;
    // International & 21Vianet Teams web shells: video viewer runs inside an iframe
    if (/(?:^|\.)teams\.(?:microsoft\.com|cloud\.microsoft|live\.com|microsoftonline\.cn|microsoft\.cn)$/i.test(hostname) && inSubFrame) {
      return true;
    }
    return false;
  }

  // ============================================================================
  // MAIN-world Message Listener
  // ============================================================================
  window.addEventListener('message', (event) => {
    if (event.source !== window || !event.data) return;

    if (event.data.type === 'OMD_TRANSCRIPT_METADATA') {
      transcriptUrl = event.data.temporaryDownloadUrl;
      updateFloatingWidgetState();
    }

    if (event.data.type === 'OMD_TRANSCRIPT_CONTEXT') {
      gFileTranscriptContext = {
        driveId: event.data.driveId || null,
        itemId: event.data.itemId || null,
        sitePath: typeof event.data.sitePath === 'string' ? event.data.sitePath : null,
        hasTranscripts: event.data.hasTranscripts,
        fileName: event.data.fileName || null
      };
      updateFloatingWidgetState();
    }

    if (event.data.type === 'OMD_SP_API_BEARER') {
      if (event.data.authorization && event.data.authorization !== spApiBearer) {
        spApiBearer = event.data.authorization;
      }
    }

    if (event.data.type === 'OMD_VIDEO_MANIFEST_URL') {
      videoManifestUrl = event.data.manifestUrl;
      if (event.data.spopactoken) videoSpopActoken = event.data.spopactoken;
      updateFloatingWidgetState();
    }

    if (event.data.type === 'OMD_TRANSCODE_DECRYPTION_KEY') {
      const kb = event.data.keyBytes;
      const iv = event.data.iv;
      if (Array.isArray(kb) && kb.length === 16 && Array.isArray(iv) && iv.length === 16) {
        transcodeDecryptKey = {
          keyBytes: new Uint8Array(kb),
          iv: new Uint8Array(iv),
          keyId: event.data.keyId || null
        };
        updateFloatingWidgetState();
      }
    }
  });

  // ============================================================================
  // oneDrive.transcode Session Capture via Resource Timing
  // ============================================================================
  const TRANSCODE_RE = /\/oneDrive\.transcode(?:\?|$)/i;
  const SESSION_PARAM_KEYS = [
    'version', 'P1', 'P2', 'P3', 'P4', 'VroomTakeover',
    'cTag', 'format', 'InputFormat', 'correlationid', 'psi', 'pn', 'ccat',
    'PlaybackSessionData', 'altTranscode', 'enableEncryption', 'kid', 'enableCdn'
  ];

  function transcodeUrlsFromPerformance() {
    try {
      return performance.getEntriesByType('resource')
        .map(e => e.name)
        .filter(u => typeof u === 'string' && TRANSCODE_RE.test(u));
    } catch (_) {
      return [];
    }
  }

  function buildTranscodeSession(urls) {
    if (!urls.length) return null;
    let base = null, driveId = null, itemId = null;
    const sessionParams = {};
    const tracks = {};
    let encryption = { enabled: false, kid: null };
    let keyUrl = null;

    for (const u of urls) {
      let url;
      try { url = new URL(u); } catch (_) { continue; }
      const q = url.searchParams;
      const part = q.get('part');

      if (!base) {
        base = url.origin + url.pathname;
        const m = url.pathname.match(/\/drives\/([^/]+)\/items\/([^/]+)\//);
        if (m) { driveId = m[1]; itemId = m[2]; }
        for (const k of SESSION_PARAM_KEYS) {
          const v = q.get(k);
          if (v !== null) sessionParams[k] = v;
        }
        if (q.get('enableEncryption') === '1') {
          encryption = { enabled: true, kid: q.get('kid') };
        }
      }

      if (part === 'key') { keyUrl = keyUrl || u; continue; }

      const trackKey = q.get('track') || 'video';
      const tr = tracks[trackKey] || (tracks[trackKey] = {
        quality: q.get('quality'), wsd: q.get('wsd'), ppd: q.get('ppd'), ppst: q.get('ppst'),
        headerOffset: q.get('headerOffset'), headerSize: q.get('headerSize'), msvb: q.get('msvb'),
        initUrl: null, sampleSegmentUrl: null, segmentTimes: new Set()
      });

      if (tr.wsd == null && q.get('wsd') != null) tr.wsd = q.get('wsd');
      if (tr.ppd == null && q.get('ppd') != null) tr.ppd = q.get('ppd');
      if (tr.ppst == null && q.get('ppst') != null) tr.ppst = q.get('ppst');
      if (tr.headerOffset == null && q.get('headerOffset') != null) tr.headerOffset = q.get('headerOffset');
      if (tr.headerSize == null && q.get('headerSize') != null) tr.headerSize = q.get('headerSize');
      if (part === 'initsegment') tr.initUrl = tr.initUrl || u;
      if (part === 'mediasegment') {
        tr.sampleSegmentUrl = tr.sampleSegmentUrl || u;
        const st = q.get('segmentTime');
        if (st != null) tr.segmentTimes.add(Number(st));
      }
    }

    const v = tracks.video;
    if (!base || !v || !v.initUrl || !v.sampleSegmentUrl) return null;

    let durationSec = null;
    try {
      const vid = document.querySelector('video');
      if (vid && isFinite(vid.duration) && vid.duration > 0) durationSec = vid.duration;
    } catch (_) { /* ignore */ }

    const outTracks = {};
    for (const [k, tr] of Object.entries(tracks)) {
      const times = [...tr.segmentTimes].sort((a, b) => a - b);
      outTracks[k] = {
        quality: tr.quality, wsd: tr.wsd, ppd: tr.ppd, ppst: tr.ppst,
        headerOffset: tr.headerOffset, headerSize: tr.headerSize, msvb: tr.msvb,
        initUrl: tr.initUrl, sampleSegmentUrl: tr.sampleSegmentUrl,
        segmentTimesSeen: times.length, firstSegmentTimes: times.slice(0, 5)
      };
    }

    return {
      base, driveId, itemId, sessionParams, encryption,
      keyUrl, tracks: outTracks, durationSec, capturedAt: new Date().toISOString()
    };
  }

  function hasTranscodeTrack(session, name) {
    const tr = session && session.tracks[name];
    return !!(tr && tr.initUrl && tr.sampleSegmentUrl);
  }

  function startTranscodeCapture() {
    if (window.__omdTranscodeCaptureStarted) return;
    window.__omdTranscodeCaptureStarted = true;

    let tries = 0;
    const MAX_TRIES = 40;
    let obs = null;
    const tick = () => {
      if (hasTranscodeTrack(transcodeSession, 'audio')) return true;
      if (!isLikelyVideoPage()) return false;
      const session = buildTranscodeSession(transcodeUrlsFromPerformance());
      if (session) {
        transcodeSession = session;
        try { updateFloatingWidgetState(); } catch (_) { /* ignore */ }
        if (hasTranscodeTrack(session, 'audio')) return true;
      }
      return false;
    };

    if (tick()) return;
    const iv = setInterval(() => {
      if (tick() || ++tries >= MAX_TRIES) {
        clearInterval(iv);
        if (obs) obs.disconnect();
      }
    }, 1500);

    try {
      obs = new PerformanceObserver(() => { if (tick()) obs.disconnect(); });
      obs.observe({ type: 'resource', buffered: true });
    } catch (_) { /* ignore */ }
  }

  // ============================================================================
  // Subtitle / Transcript Formatting & Translation Helpers
  // ============================================================================
  function timeToSeconds(timeStr) {
    const parts = String(timeStr || '0:0:0').split(':');
    const h = parseInt(parts[0] || '0', 10);
    const m = parseInt(parts[1] || '0', 10);
    const s = parseFloat(parts[2] || '0');
    return Math.round((h * 3600 + m * 60 + s) * 1000) / 1000;
  }

  function secondsToVTT(seconds) {
    const h = Math.floor(seconds / 3600).toString().padStart(2, '0');
    const m = Math.floor((seconds % 3600) / 60).toString().padStart(2, '0');
    const s = (seconds % 60).toFixed(3).padStart(6, '0');
    return `${h}:${m}:${s}`;
  }

  function secondsToSRT(seconds) {
    return secondsToVTT(seconds).replace('.', ',');
  }

  function secondsToClock(seconds) {
    return secondsToVTT(Math.floor(seconds)).slice(0, 8);
  }

  function parseTranscriptEntries(jsonText) {
    const data = JSON.parse(jsonText);
    return { raw: data, entries: Array.isArray(data.entries) ? data.entries : [] };
  }

  function resolveEntryText(entry, idx, translationState) {
    const original = entry.text || '';
    if (!translationState || !translationState.enabled || !Array.isArray(translationState.texts)) {
      return original;
    }
    const translated = translationState.texts[idx] || '';
    return TRANSLATOR.combineText(original, translated, translationState.mode || 'translated', '\n');
  }

  function convertJSONToVTT(jsonText, options = {}, translationState = null) {
    const { entries } = parseTranscriptEntries(jsonText);
    const unknown = t('unknownSpeaker');
    let vtt = 'WEBVTT\n\n';

    entries.forEach((entry, index) => {
      const start = secondsToVTT(timeToSeconds(entry.startOffset));
      const end = secondsToVTT(timeToSeconds(entry.endOffset));
      const speaker = entry.speakerDisplayName || unknown;
      const text = resolveEntryText(entry, index, translationState);
      const cueText = options.vttSpeakerNames ? `${speaker}: ${text}` : text;

      vtt += `${entry.id || index + 1}\n`;
      vtt += `${start} --> ${end}\n`;
      vtt += `<v ${speaker}>${cueText}\n\n`;
    });

    return vtt;
  }

  function convertJSONToSRT(jsonText, options = {}, translationState = null) {
    const { entries } = parseTranscriptEntries(jsonText);
    const unknown = t('unknownSpeaker');
    let srt = '';

    entries.forEach((entry, index) => {
      const start = secondsToSRT(timeToSeconds(entry.startOffset));
      const end = secondsToSRT(timeToSeconds(entry.endOffset));
      const speaker = entry.speakerDisplayName || unknown;
      const text = resolveEntryText(entry, index, translationState);
      const cueText = options.vttSpeakerNames ? `${speaker}: ${text}` : text;

      srt += `${index + 1}\n`;
      srt += `${start} --> ${end}\n`;
      srt += `${cueText}\n\n`;
    });

    return srt;
  }

  function convertJSONToGrouped(jsonText, options = {}, translationState = null) {
    const { entries } = parseTranscriptEntries(jsonText);
    const unknown = t('unknownSpeaker');
    const grouped = [];
    let currentSpeaker = null;
    let origBuffer = [];
    let transBuffer = [];
    let blockStart = null;

    const useTranslation = !!(translationState && translationState.enabled && Array.isArray(translationState.texts));
    const mode = (translationState && translationState.mode) || 'translated';

    const flush = () => {
      if (!currentSpeaker || (origBuffer.length === 0 && transBuffer.length === 0)) return;
      const stamp = (options.groupedTimestamps && blockStart)
        ? `[${secondsToClock(timeToSeconds(blockStart))}] `
        : '';
      const origJoined = origBuffer.join(' ').trim();
      const transJoined = transBuffer.join(' ').trim();
      const body = useTranslation
        ? TRANSLATOR.combineText(origJoined, transJoined, mode, '\n')
        : origJoined;
      grouped.push(`${stamp}${currentSpeaker}: ${body}`);
    };

    entries.forEach((entry, index) => {
      const speaker = entry.speakerDisplayName || unknown;
      const origText = (entry.text || '').trim();
      const transText = useTranslation ? ((translationState.texts[index] || '').trim()) : '';

      if (speaker !== currentSpeaker) {
        flush();
        currentSpeaker = speaker;
        origBuffer = origText ? [origText] : [];
        transBuffer = transText ? [transText] : [];
        blockStart = entry.startOffset;
      } else {
        if (origText) origBuffer.push(origText);
        if (transText) transBuffer.push(transText);
      }
    });

    flush();
    return grouped.join('\n\n');
  }

  function convertJSONWithTranslation(jsonText, translationState = null) {
    if (!translationState || !translationState.enabled || !Array.isArray(translationState.texts)) {
      return jsonText;
    }
    const { raw, entries } = parseTranscriptEntries(jsonText);
    const cloned = Object.assign({}, raw, {
      translationMeta: {
        provider: 'bing-free',
        sourceLanguage: translationState.detectedLanguage || translationState.from || 'auto',
        targetLanguage: translationState.to,
        mode: translationState.mode
      },
      entries: entries.map((entry, idx) => Object.assign({}, entry, {
        translatedText: translationState.texts[idx] || ''
      }))
    });
    return JSON.stringify(cloned, null, 2);
  }

  function convertJSONToSubtitleCues(jsonText, translationState = null) {
    const { entries } = parseTranscriptEntries(jsonText);
    const unknown = t('unknownSpeaker');
    const cues = [];
    entries.forEach((entry, idx) => {
      if (!entry.text) return;
      const text = resolveEntryText(entry, idx, translationState);
      cues.push({
        start: timeToSeconds(entry.startOffset),
        end: timeToSeconds(entry.endOffset),
        text: `${entry.speakerDisplayName || unknown}: ${text}`
      });
    });
    return cues;
  }

  // ============================================================================
  // Filename & Suffix Utilities
  // ============================================================================
  function escapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
  }

  function sanitizeFilename(name) {
    return String(name == null ? '' : name)
      .normalize('NFC')
      .replace(/[^\p{L}\p{N}\p{M}\s_-]/gu, '_')
      .trim();
  }

  function getDefaultBaseName() {
    if (gFileTranscriptContext && gFileTranscriptContext.fileName) {
      return gFileTranscriptContext.fileName;
    }
    return document.title;
  }

  const TRANSCRIPT_FORMATS = {
    'vtt':         { suffix: '_transcript',         extension: '.vtt' },
    'srt':         { suffix: '_transcript',         extension: '.srt' },
    'vtt-grouped': { suffix: '_transcript_grouped', extension: '.txt' },
    'json':        { suffix: '_transcript',         extension: '.json' }
  };

  function formatEntry(format) {
    return TRANSCRIPT_FORMATS[format] || TRANSCRIPT_FORMATS.vtt;
  }

  function getDefaultSuffixForFormat(format, langTag) {
    const base = formatEntry(format).suffix;
    if (langTag) {
      return `${base}_${sanitizeFilename(langTag)}`;
    }
    return base;
  }

  function getExtensionForFormat(format) {
    return formatEntry(format).extension;
  }

  function hasSuffixOverride(format) {
    return Object.prototype.hasOwnProperty.call(filenameSuffixOverrides, format);
  }

  function getSuffixForFormat(format, langTag) {
    return hasSuffixOverride(format)
      ? sanitizeFilename(filenameSuffixOverrides[format])
      : getDefaultSuffixForFormat(format, langTag);
  }

  function persistSync(obj) {
    if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.sync) {
      chrome.storage.sync.set(obj);
    }
  }

  function setSuffixOverride(format, value, langTag) {
    const cleaned = sanitizeFilename(value);
    if (cleaned === getDefaultSuffixForFormat(format, langTag)) {
      delete filenameSuffixOverrides[format];
    } else {
      filenameSuffixOverrides[format] = cleaned;
    }
    persistSync({ filenameSuffixes: filenameSuffixOverrides });
  }

  function clearSuffixOverride(format) {
    delete filenameSuffixOverrides[format];
    persistSync({ filenameSuffixes: filenameSuffixOverrides });
  }

  function getEffectiveTargetLang() {
    return translateTargetLang || defaultTargetLang || (I18N ? I18N.getDefaultBingTargetLang() : 'en');
  }

  function renderLanguageOptions(includeAuto, selectedCode) {
    const parts = [];
    if (includeAuto) {
      parts.push(`<option value="auto"${selectedCode === 'auto' ? ' selected' : ''}>${escapeHtml(t('translateAutoDetect'))}</option>`);
    }
    for (const lang of TRANSLATOR.BING_LANGUAGES) {
      const label = lang.i18nKey ? t(lang.i18nKey) : lang.code;
      parts.push(`<option value="${lang.code}"${selectedCode === lang.code ? ' selected' : ''}>${escapeHtml(label)}</option>`);
    }
    return parts.join('');
  }

  function getLanguageDisplayName(code) {
    const meta = TRANSLATOR.getLanguageMeta(code);
    return meta && meta.i18nKey ? t(meta.i18nKey) : code;
  }

  // ============================================================================
  // Transcript Modal (with Bing Free Translation)
  // ============================================================================
  function createTranscriptModal() {
    const existing = document.getElementById('omdTranscriptModal');
    if (existing) existing.remove();

    const modal = document.createElement('div');
    modal.id = 'omdTranscriptModal';

    const autoTitle = sanitizeFilename(getDefaultBaseName());
    const displayTitle = autoTitle || t('notDetected');
    const activeTarget = getEffectiveTargetLang();
    translateTargetLang = activeTarget;

    modal.innerHTML = `
      <div class="omd-modal-content">
        <div class="omd-modal-header">
          <h2>${escapeHtml(t('transcriptModalTitle'))}</h2>
          <button type="button" class="omd-modal-close" id="omdTranscriptClose">&times;</button>
        </div>

        <div class="omd-format-options">
          <div class="omd-format-option" data-format="vtt">
            <h3>${escapeHtml(t('formatVttTitle'))} <span class="omd-format-badge">.vtt</span></h3>
            <p>${escapeHtml(t('formatVttDesc'))}</p>
            <label class="omd-toggle" title="${escapeHtml(t('toggleSpeakerNamesTooltip'))}">
              <input type="checkbox" data-option="vttSpeakerNames" />
              <span>${escapeHtml(t('toggleSpeakerNames'))}</span>
            </label>
            <div class="omd-format-sample" data-preview="vtt">${escapeHtml(t('loadingPreview'))}</div>
          </div>

          <div class="omd-format-option" data-format="srt">
            <h3>${escapeHtml(t('formatSrtTitle'))} <span class="omd-format-badge">.srt</span></h3>
            <p>${escapeHtml(t('formatSrtDesc'))}</p>
            <label class="omd-toggle" title="${escapeHtml(t('toggleSpeakerNamesTooltip'))}">
              <input type="checkbox" data-option="vttSpeakerNames" />
              <span>${escapeHtml(t('toggleSpeakerNames'))}</span>
            </label>
            <div class="omd-format-sample" data-preview="srt">${escapeHtml(t('loadingPreview'))}</div>
          </div>

          <div class="omd-format-option" data-format="vtt-grouped">
            <h3>${escapeHtml(t('formatGroupedTitle'))} <span class="omd-format-badge">.txt</span></h3>
            <p>${escapeHtml(t('formatGroupedDesc'))}</p>
            <label class="omd-toggle" title="${escapeHtml(t('toggleTimestampsTooltip'))}">
              <input type="checkbox" data-option="groupedTimestamps" />
              <span>${escapeHtml(t('toggleTimestamps'))}</span>
            </label>
            <div class="omd-format-sample" data-preview="vtt-grouped">${escapeHtml(t('loadingPreview'))}</div>
          </div>

          <div class="omd-format-option" data-format="json">
            <h3>${escapeHtml(t('formatJsonTitle'))} <span class="omd-format-badge">.json</span></h3>
            <p>${escapeHtml(t('formatJsonDesc'))}</p>
            <div class="omd-format-sample" data-preview="json">${escapeHtml(t('loadingPreview'))}</div>
          </div>
        </div>

        <div class="omd-translate-panel">
          <div class="omd-translate-header">
            <div class="omd-translate-title-group">
              <label class="omd-toggle omd-translate-toggle">
                <input type="checkbox" id="omdTranslateToggle" ${translateEnabled ? 'checked' : ''} />
                <span>${escapeHtml(t('translateEnableLabel'))}</span>
              </label>
              <span class="omd-bing-badge">${escapeHtml(t('translateBadgeFreeBing'))}</span>
            </div>
          </div>

          <div class="omd-translate-controls" id="omdTranslateControls" ${translateEnabled ? '' : 'hidden'}>
            <div class="omd-translate-grid">
              <div class="omd-field">
                <label for="omdTranslateSource">${escapeHtml(t('translateSourceLabel'))}</label>
                <select id="omdTranslateSource" class="omd-select">
                  ${renderLanguageOptions(true, translateSourceLang)}
                </select>
              </div>

              <div class="omd-field">
                <label for="omdTranslateTarget">${escapeHtml(t('translateTargetLabel'))}</label>
                <select id="omdTranslateTarget" class="omd-select">
                  ${renderLanguageOptions(false, activeTarget)}
                </select>
              </div>

              <div class="omd-field">
                <label for="omdTranslateMode">${escapeHtml(t('translateModeLabel'))}</label>
                <select id="omdTranslateMode" class="omd-select">
                  <option value="bilingual-orig-top"${translateOutputMode === 'bilingual-orig-top' ? ' selected' : ''}>${escapeHtml(t('translateModeBilingualOrigTop'))}</option>
                  <option value="bilingual-trans-top"${translateOutputMode === 'bilingual-trans-top' ? ' selected' : ''}>${escapeHtml(t('translateModeBilingualTransTop'))}</option>
                  <option value="translated"${translateOutputMode === 'translated' ? ' selected' : ''}>${escapeHtml(t('translateModeTranslatedOnly'))}</option>
                </select>
              </div>

              <button type="button" class="omd-translate-action-btn" id="omdTranslateRunBtn">${escapeHtml(t('translateBtnStart'))}</button>
            </div>

            <div class="omd-translate-progress-wrap" id="omdTranslateProgressWrap" hidden>
              <div class="omd-progress-track">
                <div class="omd-progress-bar" id="omdTranslateProgressBar"></div>
              </div>
              <div class="omd-status-text" id="omdTranslateStatus"></div>
            </div>
          </div>
        </div>

        <div class="omd-filename-section">
          <label for="omdFilenameInput" class="omd-filename-label">
            <span>${escapeHtml(t('filenameLabel'))}</span>
            <span class="omd-auto-detected">${escapeHtml(t('filenameAutoDetected', displayTitle))}</span>
          </label>
          <div class="omd-filename-input-wrap">
            <input type="text" id="omdFilenameInput" class="omd-filename-input"
              placeholder="${escapeHtml(t('filenamePlaceholder'))}"
              value="${escapeHtml(autoTitle)}" required />
            <input type="text" id="omdFilenameSuffix" class="omd-filename-suffix"
              spellcheck="false" autocomplete="off" />
            <button type="button" class="omd-filename-suffix-reset" id="omdFilenameSuffixReset"
              title="${escapeHtml(t('filenameSuffixResetTitle'))}" hidden>&#8634;</button>
            <span class="omd-filename-extension" id="omdFilenameExtension">.vtt</span>
          </div>
          <div class="omd-filename-hint">${escapeHtml(t('filenameHint'))}</div>
        </div>

        <div class="omd-modal-actions">
          <a class="omd-modal-credit" href="${PROJECT_GITHUB_URL}" target="_blank" rel="noopener noreferrer">
            ${GITHUB_SVG}<span>${escapeHtml(t('modalFooterCredit', PROJECT_AUTHOR))}</span>
          </a>
          <div class="omd-modal-actions-right">
            <button type="button" class="omd-btn omd-btn-cancel" id="omdTranscriptCancel">${escapeHtml(t('btnCancel'))}</button>
            <button type="button" class="omd-btn omd-btn-primary" id="omdTranscriptDownload">${escapeHtml(t('btnDownload'))}</button>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modal);

    const filenameInput = modal.querySelector('#omdFilenameInput');
    const suffixInput = modal.querySelector('#omdFilenameSuffix');
    const suffixReset = modal.querySelector('#omdFilenameSuffixReset');
    const extSpan = modal.querySelector('#omdFilenameExtension');
    const downloadBtn = modal.querySelector('#omdTranscriptDownload');
    const translateToggle = modal.querySelector('#omdTranslateToggle');
    const translateControls = modal.querySelector('#omdTranslateControls');
    const sourceSel = modal.querySelector('#omdTranslateSource');
    const targetSel = modal.querySelector('#omdTranslateTarget');
    const modeSel = modal.querySelector('#omdTranslateMode');
    const runTranslateBtn = modal.querySelector('#omdTranslateRunBtn');
    const progressWrap = modal.querySelector('#omdTranslateProgressWrap');
    const progressBar = modal.querySelector('#omdTranslateProgressBar');
    const statusEl = modal.querySelector('#omdTranslateStatus');

    let translateAbort = null;
    let activeTranslation = null; // { texts, detectedLanguage, from, to, mode }

    function currentLangTagForSuffix() {
      if (!translateEnabled) return null;
      const prefix = translateOutputMode === 'translated' ? '' : 'bi_';
      return `${prefix}${translateTargetLang}`;
    }

    function getActiveTranslationState() {
      if (!translateEnabled) return null;
      const cached = TRANSLATOR.getCachedTranslation(transcriptUrl || 'current', translateSourceLang, translateTargetLang);
      const record = activeTranslation && activeTranslation.from === translateSourceLang && activeTranslation.to === translateTargetLang
        ? activeTranslation
        : (cached ? Object.assign({}, cached, { from: translateSourceLang, to: translateTargetLang }) : null);
      if (!record) return null;
      return {
        enabled: true,
        texts: record.texts,
        detectedLanguage: record.detectedLanguage,
        from: translateSourceLang,
        to: translateTargetLang,
        mode: translateOutputMode
      };
    }

    function refreshPreviews() {
      if (!transcriptData) return;
      const trState = getActiveTranslationState();

      const vtt = convertJSONToVTT(transcriptData, transcriptOptions, trState);
      const srt = convertJSONToSRT(transcriptData, transcriptOptions, trState);
      const grouped = convertJSONToGrouped(transcriptData, transcriptOptions, trState);
      const jsonOut = convertJSONWithTranslation(transcriptData, trState);

      modal.querySelector('[data-preview="vtt"]').textContent = vtt.substring(0, 600) + (vtt.length > 600 ? '...' : '');
      modal.querySelector('[data-preview="srt"]').textContent = srt.substring(0, 600) + (srt.length > 600 ? '...' : '');
      modal.querySelector('[data-preview="vtt-grouped"]').textContent = grouped.substring(0, 600) + (grouped.length > 600 ? '...' : '');
      try {
        const pretty = trState ? jsonOut : JSON.stringify(JSON.parse(jsonOut), null, 2);
        modal.querySelector('[data-preview="json"]').textContent = pretty.substring(0, 600) + (pretty.length > 600 ? '...' : '');
      } catch (_) {
        modal.querySelector('[data-preview="json"]').textContent = jsonOut.substring(0, 600);
      }
    }

    function syncCachedStatus() {
      if (!translateEnabled) return;
      const cached = TRANSLATOR.getCachedTranslation(transcriptUrl || 'current', translateSourceLang, translateTargetLang);
      if (cached) {
        activeTranslation = Object.assign({}, cached, { from: translateSourceLang, to: translateTargetLang });
        progressWrap.hidden = false;
        progressBar.className = 'omd-progress-bar complete';
        progressBar.style.width = '100%';
        statusEl.className = 'omd-status-text success';
        statusEl.textContent = t('translateStatusCached', cached.texts.length);
        runTranslateBtn.textContent = t('translateBtnRetranslate');
      } else {
        activeTranslation = null;
        runTranslateBtn.textContent = t('translateBtnStart');
        if (!translateAbort) {
          progressWrap.hidden = true;
          statusEl.textContent = '';
        }
      }
    }

    function updateDownloadButtonLabel() {
      const map = {
        'vtt': t('btnDownloadVtt'),
        'srt': t('btnDownloadSrt'),
        'vtt-grouped': t('btnDownloadGrouped'),
        'json': t('btnDownloadJson')
      };
      downloadBtn.textContent = map[selectedFormat] || t('btnDownload');
    }

    function renderSuffixField(format) {
      const tag = currentLangTagForSuffix();
      const val = getSuffixForFormat(format, tag);
      suffixInput.value = val;
      suffixInput.size = Math.max(val.length, 1);
      suffixReset.hidden = !hasSuffixOverride(format);
      extSpan.textContent = getExtensionForFormat(format);
    }

    async function runTranslation(forceRefresh = false) {
      if (!transcriptData) return false;
      const { entries } = parseTranscriptEntries(transcriptData);
      const sourceTexts = entries.map(e => e.text || '');

      translateAbort = new AbortController();
      runTranslateBtn.textContent = t('translateBtnCancel');
      runTranslateBtn.classList.add('cancelling');
      downloadBtn.disabled = true;
      progressWrap.hidden = false;
      progressBar.className = 'omd-progress-bar';
      progressBar.style.width = '0%';
      statusEl.className = 'omd-status-text';
      statusEl.textContent = t('translateStatusProgress', [0, sourceTexts.length]);

      try {
        const res = await TRANSLATOR.translateTexts(sourceTexts, {
          from: translateSourceLang,
          to: translateTargetLang,
          cacheId: transcriptUrl || 'current',
          forceRefresh,
          signal: translateAbort.signal,
          onProgress: (done, total) => {
            const pct = total > 0 ? Math.round((done / total) * 100) : 100;
            progressBar.style.width = `${pct}%`;
            statusEl.textContent = t('translateStatusProgress', [done, total]);
          }
        });

        activeTranslation = {
          texts: res.texts,
          detectedLanguage: res.detectedLanguage,
          from: translateSourceLang,
          to: translateTargetLang
        };
        progressBar.style.width = '100%';
        progressBar.classList.add('complete');
        statusEl.className = 'omd-status-text success';
        statusEl.textContent = t('translateStatusDone', [res.texts.length, getLanguageDisplayName(translateTargetLang)]);
        refreshPreviews();
        return true;
      } catch (err) {
        if (err && err.name === 'AbortError') {
          statusEl.className = 'omd-status-text';
          statusEl.textContent = t('translateStatusCancelled');
        } else {
          progressBar.classList.add('error');
          statusEl.className = 'omd-status-text error';
          statusEl.textContent = t('translateStatusError', err && err.message ? err.message : String(err));
        }
        return false;
      } finally {
        translateAbort = null;
        runTranslateBtn.classList.remove('cancelling');
        runTranslateBtn.textContent = getActiveTranslationState() ? t('translateBtnRetranslate') : t('translateBtnStart');
        downloadBtn.disabled = false;
      }
    }

    // Format card selection
    const cards = modal.querySelectorAll('.omd-format-option');
    cards.forEach(card => {
      card.addEventListener('click', () => {
        cards.forEach(c => c.classList.remove('selected'));
        card.classList.add('selected');
        selectedFormat = card.getAttribute('data-format');
        updateDownloadButtonLabel();
        renderSuffixField(selectedFormat);
        persistSync({ defaultFormat: selectedFormat });
      });
    });

    // Per-format toggles (sync vttSpeakerNames across VTT and SRT cards)
    modal.querySelectorAll('.omd-format-option input[type="checkbox"]').forEach(cb => {
      const key = cb.getAttribute('data-option');
      cb.checked = !!transcriptOptions[key];
      cb.addEventListener('change', () => {
        transcriptOptions[key] = cb.checked;
        modal.querySelectorAll(`.omd-format-option input[data-option="${key}"]`).forEach(other => {
          other.checked = cb.checked;
        });
        persistSync({ transcriptOptions });
        refreshPreviews();
      });
    });

    // Translation controls
    translateToggle.addEventListener('change', () => {
      translateEnabled = translateToggle.checked;
      translateControls.hidden = !translateEnabled;
      persistSync({ translateEnabled });
      syncCachedStatus();
      renderSuffixField(selectedFormat);
      refreshPreviews();
    });

    sourceSel.addEventListener('change', () => {
      translateSourceLang = sourceSel.value;
      persistSync({ translateSourceLang });
      syncCachedStatus();
      refreshPreviews();
    });

    targetSel.addEventListener('change', () => {
      translateTargetLang = targetSel.value;
      persistSync({ defaultTargetLang: translateTargetLang });
      syncCachedStatus();
      renderSuffixField(selectedFormat);
      refreshPreviews();
    });

    modeSel.addEventListener('change', () => {
      translateOutputMode = modeSel.value;
      persistSync({ translateOutputMode });
      renderSuffixField(selectedFormat);
      refreshPreviews();
    });

    runTranslateBtn.addEventListener('click', () => {
      if (translateAbort) {
        translateAbort.abort();
        return;
      }
      const hasExisting = !!getActiveTranslationState();
      runTranslation(hasExisting);
    });

    // Filename & suffix inputs
    filenameInput.addEventListener('blur', (e) => {
      e.target.value = sanitizeFilename(e.target.value);
    });

    suffixInput.addEventListener('input', () => {
      suffixInput.size = Math.max(suffixInput.value.length, 1);
    });

    suffixInput.addEventListener('blur', () => {
      setSuffixOverride(selectedFormat, suffixInput.value, currentLangTagForSuffix());
      renderSuffixField(selectedFormat);
    });

    suffixInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        suffixInput.blur();
      }
    });

    suffixReset.addEventListener('click', () => {
      clearSuffixOverride(selectedFormat);
      renderSuffixField(selectedFormat);
    });

    function closeModal() {
      if (translateAbort) {
        translateAbort.abort();
        translateAbort = null;
      }
      modal.classList.remove('show');
    }

    modal.querySelector('#omdTranscriptClose').addEventListener('click', closeModal);
    modal.querySelector('#omdTranscriptCancel').addEventListener('click', closeModal);
    modal.addEventListener('click', (e) => { if (e.target === modal) closeModal(); });

    downloadBtn.addEventListener('click', async () => {
      const baseName = filenameInput.value.trim();
      if (!baseName) {
        filenameInput.classList.add('error');
        alert(t('filenameRequiredAlert'));
        return;
      }
      filenameInput.classList.remove('error');

      // Auto-translate before download if translation is enabled but not yet cached
      if (translateEnabled && !getActiveTranslationState()) {
        const ok = await runTranslation(false);
        if (!ok) return;
      }

      const trState = getActiveTranslationState();
      closeModal();
      proceedWithTranscriptDownload(baseName, suffixInput.value, trState);
    });

    // Initialize default selected card & previews
    const initialCard = modal.querySelector(`.omd-format-option[data-format="${selectedFormat}"]`)
      || modal.querySelector('.omd-format-option[data-format="vtt"]');
    if (initialCard) {
      initialCard.classList.add('selected');
      selectedFormat = initialCard.getAttribute('data-format');
    }
    updateDownloadButtonLabel();
    syncCachedStatus();
    renderSuffixField(selectedFormat);
    refreshPreviews();

    return modal;
  }

  function showTranscriptModal() {
    const modal = createTranscriptModal();
    modal.classList.add('show');
  }

  function proceedWithTranscriptDownload(customFilename, customSuffix, translationState) {
    if (!transcriptData) {
      alert(t('errNoTranscriptData'));
      return;
    }

    let outputData;
    if (selectedFormat === 'vtt') {
      outputData = convertJSONToVTT(transcriptData, transcriptOptions, translationState);
    } else if (selectedFormat === 'srt') {
      outputData = convertJSONToSRT(transcriptData, transcriptOptions, translationState);
    } else if (selectedFormat === 'vtt-grouped') {
      outputData = convertJSONToGrouped(transcriptData, transcriptOptions, translationState);
    } else {
      outputData = convertJSONWithTranslation(transcriptData, translationState);
    }

    const langTag = translationState
      ? `${translationState.mode === 'translated' ? '' : 'bi_'}${translationState.to}`
      : null;
    const suffix = sanitizeFilename(
      typeof customSuffix === 'undefined' ? getSuffixForFormat(selectedFormat, langTag) : customSuffix
    );
    const ext = getExtensionForFormat(selectedFormat);
    const safeName = sanitizeFilename(customFilename) || 'transcript';
    downloadFileBlob(outputData, `${safeName}${suffix}${ext}`);
  }

  function downloadFileBlob(data, filename) {
    const mimeTypes = {
      '.json': 'application/json;charset=utf-8',
      '.vtt':  'text/vtt;charset=utf-8',
      '.srt':  'application/x-subrip;charset=utf-8',
      '.txt':  'text/plain;charset=utf-8',
      '.mp4':  'video/mp4',
      '.m4a':  'audio/mp4'
    };
    const dot = filename.lastIndexOf('.');
    const ext = dot !== -1 ? filename.substring(dot).toLowerCase() : '';
    const mimeType = mimeTypes[ext] || 'application/octet-stream';

    const blob = new Blob(Array.isArray(data) ? data : [data], { type: mimeType });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  // ============================================================================
  // Transcript Discovery & Fetching (Global & 21Vianet)
  // ============================================================================
  function deriveTranscriptContext() {
    let driveId = null, itemId = null, sitePath = null;

    if (videoManifestUrl) {
      try {
        const docidRaw = new URL(videoManifestUrl).searchParams.get('docid');
        if (docidRaw) {
          const docUrl = new URL(decodeURIComponent(docidRaw));
          const m = docUrl.pathname.match(/^((?:\/(?:personal|sites|teams)\/[^/]+)?)\/_api\/v[0-9.]+\/drives\/([^/]+)\/items\/([^/?]+)/i);
          if (m) {
            sitePath = m[1] || '';
            driveId = m[2];
            itemId = m[3];
          }
        }
      } catch (_) { /* ignore */ }
    }

    if ((!driveId || !itemId || sitePath === null) && gFileTranscriptContext) {
      if (!driveId) driveId = gFileTranscriptContext.driveId || null;
      if (!itemId) itemId = gFileTranscriptContext.itemId || null;
      if (sitePath === null && typeof gFileTranscriptContext.sitePath === 'string') {
        sitePath = gFileTranscriptContext.sitePath;
      }
    }

    if (sitePath === null) {
      const m = window.location.pathname.match(/^\/(?:personal|sites|teams)\/[^/]+/i);
      sitePath = m ? m[0] : '';
    }

    return { driveId, itemId, sitePath };
  }

  function requestTranscriptContext() {
    try { window.postMessage({ type: 'OMD_REQUEST_CONTEXT' }, '*'); } catch (_) { /* ignore */ }
  }

  function waitForTranscriptContext(timeoutMs) {
    return new Promise((resolve) => {
      const haveIt = () => !!(gFileTranscriptContext && gFileTranscriptContext.driveId && gFileTranscriptContext.itemId);
      if (haveIt()) { resolve(true); return; }
      requestTranscriptContext();
      const start = Date.now();
      const iv = setInterval(() => {
        if (haveIt() || Date.now() - start > timeoutMs) {
          clearInterval(iv);
          resolve(haveIt());
        }
      }, 100);
    });
  }

  async function fetchTranscriptUrl() {
    if (!videoManifestUrl && !(gFileTranscriptContext && gFileTranscriptContext.driveId)) {
      await waitForTranscriptContext(1500);
    }

    if (gFileTranscriptContext && gFileTranscriptContext.hasTranscripts === false) {
      return { status: 'none' };
    }

    const { driveId, itemId, sitePath } = deriveTranscriptContext();
    if (!driveId || !itemId) {
      return { status: 'unknown' };
    }

    const baseUrl = `${window.location.origin}${sitePath || ''}/_api/v2.1/drives/${driveId}/items/${itemId}`;
    const expandUrl = `${baseUrl}?select=media%2Ftranscripts%2CaudioTracks&%24expand=media%2Ftranscripts%2Cmedia%2FaudioTracks`;
    const collectionUrl = `${baseUrl}/media/transcripts`;

    const headers = { 'Accept': 'application/json' };
    if (spApiBearer) headers['Authorization'] = spApiBearer;

    let resp = await fetch(expandUrl, { credentials: 'include', headers });
    if (!resp.ok) {
      resp = await fetch(collectionUrl, { credentials: 'include', headers });
    }
    if (!resp.ok) {
      return { status: 'unknown' };
    }
    const data = await resp.json();

    let transcript = null;
    if (data && data.media && Array.isArray(data.media.transcripts) && data.media.transcripts.length > 0) {
      transcript = data.media.transcripts.find(tr => tr.isDefault) || data.media.transcripts[0];
    } else if (data && Array.isArray(data.value) && data.value.length > 0 && data.value[0].temporaryDownloadUrl) {
      transcript = data.value.find(tr => tr.isDefault) || data.value[0];
    } else if (data && data.temporaryDownloadUrl) {
      transcript = data;
    }

    if (transcript && transcript.temporaryDownloadUrl) {
      transcriptUrl = transcript.temporaryDownloadUrl;
      updateFloatingWidgetState();
      return { status: 'ok', url: transcriptUrl };
    }

    const definitivelyEmpty =
      (data && data.media && (!Array.isArray(data.media.transcripts) || data.media.transcripts.length === 0)) ||
      (data && Array.isArray(data.value) && data.value.length === 0);

    return { status: definitivelyEmpty ? 'none' : 'unknown' };
  }

  async function fetchTranscriptJson() {
    let jsonUrl = transcriptUrl.includes('?')
      ? `${transcriptUrl}&format=json`
      : `${transcriptUrl}?format=json`;
    jsonUrl = rewriteMcasTranscriptUrl(jsonUrl);

    const resp = await fetch(jsonUrl);
    if (!resp.ok) {
      throw new Error(`HTTP ${resp.status}: ${resp.statusText}`);
    }
    return resp.text();
  }

  async function loadTranscriptForSubtitles() {
    if (transcriptData) return transcriptData;
    if (!transcriptUrl) await fetchTranscriptUrl();
    if (!transcriptUrl) return null;
    transcriptData = await fetchTranscriptJson();
    return transcriptData;
  }

  async function handleTranscriptClick(event) {
    event.preventDefault();
    event.stopPropagation();

    let fetchResult = null;
    if (!transcriptUrl) {
      try {
        fetchResult = await fetchTranscriptUrl();
      } catch (e) {
        console.error('[OneMeetDown] Proactive transcript metadata fetch failed:', e);
      }
    }

    if (!transcriptUrl) {
      showNoTranscriptWarning((fetchResult && fetchResult.status) || 'unknown');
      return;
    }

    try {
      transcriptData = await fetchTranscriptJson();
      showTranscriptModal();
    } catch (err) {
      alert(t('errDownloadingTranscript', err && err.message ? err.message : String(err)));
    }
  }

  // ============================================================================
  // DASH Manifest Parser & Browser-Native Video Downloader
  // ============================================================================
  function hexToBytes(hex) {
    const out = new Uint8Array(hex.length / 2);
    for (let i = 0; i < out.length; i++) out[i] = parseInt(hex.substr(i * 2, 2), 16);
    return out;
  }

  function parseDashManifest(xmlText, manifestUrl) {
    const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
    if (doc.querySelector('parsererror')) {
      throw new Error('Failed to parse DASH manifest XML');
    }

    const baseUrlEl = doc.querySelector('BaseURL');
    const manifestDerivedBase = manifestUrl.split('?')[0].replace(/\/[^/]*$/, '/');
    const baseUrl = (baseUrlEl && baseUrlEl.textContent.trim()) || manifestDerivedBase;

    function toAbsolute(url) {
      if (!url) return '';
      if (/^https:\/\//i.test(url)) return url;
      if (/^[a-z][a-z0-9+\-.]*:/i.test(url)) throw new Error('Unsafe URL scheme in manifest: ' + url);
      return new URL(url, baseUrl).href;
    }

    function expandTemplate(tpl, repId, bandwidth, number, time) {
      return tpl
        .replace(/\$RepresentationID\$/g, repId)
        .replace(/\$Bandwidth\$/g, bandwidth)
        .replace(/\$Number%0(\d+)d\$/g, (_, w) => String(number).padStart(parseInt(w, 10), '0'))
        .replace(/\$Number\$/g, String(number))
        .replace(/\$Time\$/g, String(time));
    }

    const adaptationSets = Array.from(doc.querySelectorAll('AdaptationSet'));
    const isMuxed = adaptationSets.length === 1;
    const tracks = [];

    for (const as of adaptationSets) {
      let type = as.getAttribute('contentType') || '';
      if (!type) {
        const mime = as.getAttribute('mimeType') || '';
        type = mime.startsWith('video') ? 'video' : mime.startsWith('audio') ? 'audio' : '';
      }
      if (isMuxed) type = 'muxed';

      const reps = Array.from(as.querySelectorAll('Representation'))
        .sort((a, b) => parseInt(b.getAttribute('bandwidth') || '0', 10) - parseInt(a.getAttribute('bandwidth') || '0', 10));
      const rep = reps[0];
      if (!rep) continue;

      const repId = rep.getAttribute('id') || '';
      const bandwidth = rep.getAttribute('bandwidth') || '';
      const mimeType = rep.getAttribute('mimeType') || as.getAttribute('mimeType') || '';

      const segTpl = rep.querySelector('SegmentTemplate') || as.querySelector('SegmentTemplate');
      if (!segTpl) continue;

      const startNumber = parseInt(segTpl.getAttribute('startNumber') || '1', 10);
      const initTpl = segTpl.getAttribute('initialization') || '';
      const mediaTpl = segTpl.getAttribute('media') || '';
      const initUrl = toAbsolute(expandTemplate(initTpl, repId, bandwidth, startNumber, 0));
      const segments = [];

      const timeline = segTpl.querySelector('SegmentTimeline');
      if (timeline) {
        let timeVal = 0, segNum = startNumber;
        for (const s of timeline.querySelectorAll('S')) {
          const sT = s.getAttribute('t');
          if (sT !== null) timeVal = parseInt(sT, 10);
          const d = parseInt(s.getAttribute('d') || '0', 10);
          const r = parseInt(s.getAttribute('r') || '0', 10);
          for (let i = 0; i <= r; i++) {
            segments.push(toAbsolute(expandTemplate(mediaTpl, repId, bandwidth, segNum, timeVal)));
            timeVal += d;
            segNum++;
          }
        }
      } else {
        const duration = parseInt(segTpl.getAttribute('duration') || '0', 10);
        const timescale = parseInt(segTpl.getAttribute('timescale') || '1', 10);
        const period = as.closest('Period');
        const periodDur = period ? (() => {
          const m = (period.getAttribute('duration') || '').match(/PT(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?/);
          return m ? parseInt(m[1] || '0', 10) * 3600 + parseInt(m[2] || '0', 10) * 60 + parseFloat(m[3] || '0') : 0;
        })() : 0;
        if (duration > 0 && periodDur > 0) {
          const count = Math.ceil(periodDur / (duration / timescale));
          for (let i = 0; i < count; i++) {
            segments.push(toAbsolute(expandTemplate(mediaTpl, repId, bandwidth, startNumber + i, i * duration)));
          }
        }
      }

      let encryption = null;
      const seaCp = [...as.querySelectorAll('ContentProtection')].find(cp =>
        cp.getAttribute('schemeIdUri') === 'urn:mpeg:dash:sea:2012'
      );
      if (seaCp) {
        const segEnc = seaCp.querySelector('SegmentEncryption');
        const scheme = segEnc ? segEnc.getAttribute('schemeIdUri') : '';
        const periodEl = seaCp.querySelector('CryptoPeriod');
        const keyUri = periodEl ? periodEl.getAttribute('keyUriTemplate') : null;
        const ivAttr = periodEl ? (periodEl.getAttribute('IV') || '') : '';
        if (/aes128-cbc/i.test(scheme) && keyUri && ivAttr) {
          encryption = {
            scheme: 'aes-128-cbc',
            keyUri,
            iv: hexToBytes(ivAttr.replace(/^0x/i, ''))
          };
        }
      }

      tracks.push({ type, mimeType, initUrl, segments, encryption });
    }

    return tracks;
  }

  function hasHardDrmScheme(xmlText) {
    const HARD_DRM_SCHEMES = [
      'edef8ba9-79d6-4ace-a3c8-27dcd51d21ed', // Widevine
      '9a04f079-9840-4286-ab92-e65be0885f95', // PlayReady
      '94ce86fb-07ff-4f43-adb8-93d2fa968ca2'  // FairPlay
    ];
    const cpSchemes = [...xmlText.matchAll(/<ContentProtection\b[^>]*schemeIdUri="([^"]+)"/gi)]
      .map(m => m[1].toLowerCase());
    return cpSchemes.some(s => HARD_DRM_SCHEMES.some(uuid => s.includes(uuid)));
  }

  function abortableSleep(ms, signal) {
    return new Promise((resolve, reject) => {
      if (signal && signal.aborted) {
        reject(Object.assign(new Error('Cancelled'), { name: 'AbortError' }));
        return;
      }
      const timer = setTimeout(() => {
        if (signal) signal.removeEventListener('abort', onAbort);
        resolve();
      }, ms);
      function onAbort() {
        clearTimeout(timer);
        reject(Object.assign(new Error('Cancelled'), { name: 'AbortError' }));
      }
      if (signal) signal.addEventListener('abort', onAbort, { once: true });
    });
  }

  function isRetriableStatus(status) {
    return status === 408 || status === 409 || status === 429 || (status >= 500 && status <= 599);
  }

  async function fetchWithRetry(url, init, signal, onThrottle, maxAttempts = 8) {
    let attempt = 0;
    for (;;) {
      attempt++;
      if (signal && signal.aborted) {
        throw Object.assign(new Error('Cancelled'), { name: 'AbortError' });
      }
      let resp;
      try {
        resp = await fetch(url, init);
      } catch (e) {
        if (e.name === 'AbortError') throw e;
        if (attempt >= maxAttempts) throw e;
        const delayMs = Math.min(1000 * Math.pow(2, attempt - 1), 30000);
        if (onThrottle) onThrottle({ attempt, delayMs, status: 0 });
        await abortableSleep(delayMs, signal);
        continue;
      }
      if (isRetriableStatus(resp.status) && attempt < maxAttempts) {
        const headerSecs = parseInt(resp.headers.get('Retry-After'), 10);
        const delayMs = Number.isFinite(headerSecs) && headerSecs > 0
          ? Math.min(headerSecs * 1000, 30000)
          : Math.min(1000 * Math.pow(2, attempt - 1), 30000);
        if (onThrottle) onThrottle({ attempt, delayMs, status: resp.status });
        await abortableSleep(delayMs, signal);
        continue;
      }
      return resp;
    }
  }

  function segmentFailureMessage(what, status) {
    if (isRetriableStatus(status)) {
      return t('videoErrorRetryExhausted', [what, status]);
    }
    return `${what}: HTTP ${status}`;
  }

  async function downloadDashSegments(tracks, onProgress, signal) {
    const concurrency = videoDownloadConcurrency;
    const totalSegs = tracks.reduce((s, tr) => s + (tr.initUrl ? 1 : 0) + tr.segments.length, 0);
    let done = 0;

    function reportProgress(text) { onProgress(done, totalSegs, text); }
    function noteThrottle({ attempt, delayMs, status }) {
      reportProgress(t('videoStatusThrottleBackoff', [status || 'network', Math.round(delayMs / 1000), attempt]));
    }

    const trackStates = await Promise.all(tracks.map(async (track) => {
      const label = tracks.length > 1 ? ` (${track.type})` : '';
      let cryptoKey = null;

      if (track.encryption) {
        if (track.encryption.keyBytes) {
          cryptoKey = await crypto.subtle.importKey('raw', track.encryption.keyBytes, { name: 'AES-CBC' }, false, ['decrypt']);
        } else {
          reportProgress(t('videoStatusFetchingKey', label));
          const keyInit = mediaCdnFetchInit(track.encryption.keyUri, { signal });
          const keyResp = await fetchWithRetry(track.encryption.keyUri, keyInit, signal, noteThrottle);
          if (!keyResp.ok) throw new Error(segmentFailureMessage('Key', keyResp.status));
          const keyBuf = await keyResp.arrayBuffer();
          cryptoKey = await crypto.subtle.importKey('raw', keyBuf, { name: 'AES-CBC' }, false, ['decrypt']);
        }
      }

      async function decryptIfNeeded(buf) {
        if (!cryptoKey) return buf;
        return await crypto.subtle.decrypt({ name: 'AES-CBC', iv: track.encryption.iv }, cryptoKey, buf);
      }

      const orderedBufs = new Array((track.initUrl ? 1 : 0) + track.segments.length);
      let segStart = 0;
      if (track.initUrl) {
        reportProgress(t('videoStatusFetchingInit', label));
        const initOpts = mediaCdnFetchInit(track.initUrl, { signal });
        const r = await fetchWithRetry(track.initUrl, initOpts, signal, noteThrottle);
        if (!r.ok) throw new Error(segmentFailureMessage('Init', r.status));
        orderedBufs[0] = await decryptIfNeeded(await r.arrayBuffer());
        done++;
        segStart = 1;
      }

      return { track, label, orderedBufs, segStart, decryptIfNeeded };
    }));

    const queue = [];
    for (const st of trackStates) {
      for (let si = 0; si < st.track.segments.length; si++) queue.push({ st, si });
    }
    reportProgress(t('videoStatusDownloadingStart', [queue.length, concurrency]));

    await new Promise((resolve, reject) => {
      if (queue.length === 0) { resolve(); return; }
      let qIdx = 0, inFlight = 0, rejected = false;

      function launch() {
        while (!rejected && inFlight < concurrency && qIdx < queue.length) {
          if (signal && signal.aborted) {
            rejected = true;
            reject(Object.assign(new Error('Cancelled'), { name: 'AbortError' }));
            return;
          }
          const job = queue[qIdx++];
          inFlight++;
          const segUrl = job.st.track.segments[job.si];
          const segInit = mediaCdnFetchInit(segUrl, { signal });
          fetchWithRetry(segUrl, segInit, signal, noteThrottle)
            .then(r => {
              if (!r.ok) throw new Error(segmentFailureMessage('Segment', r.status));
              return r.arrayBuffer();
            })
            .then(job.st.decryptIfNeeded)
            .then(buf => {
              if (rejected) return;
              job.st.orderedBufs[job.st.segStart + job.si] = buf;
              done++;
              reportProgress(t('videoStatusDownloadingProgress', [done, totalSegs]));
              inFlight--;
              if (inFlight === 0 && qIdx >= queue.length) resolve();
              else launch();
            })
            .catch(err => {
              if (rejected) return;
              rejected = true;
              reject(err);
            });
        }
      }
      launch();
    });

    return trackStates.map(s => s.orderedBufs);
  }

  // ============================================================================
  // Off-thread MP4 Muxer Bridge
  // ============================================================================
  let _muxWorkerBlobUrl = null;
  async function getMuxWorkerUrl() {
    if (_muxWorkerBlobUrl) return _muxWorkerBlobUrl;
    const resp = await fetch(chrome.runtime.getURL('mux-worker.js'));
    if (!resp.ok) throw new Error(`mux-worker fetch failed: HTTP ${resp.status}`);
    const src = await resp.text();
    _muxWorkerBlobUrl = URL.createObjectURL(new Blob([src], { type: 'application/javascript' }));
    return _muxWorkerBlobUrl;
  }

  let _transferablesSupported = null;
  function isArrayBufferLike(b) {
    return b != null && Object.prototype.toString.call(b) === '[object ArrayBuffer]';
  }
  function normalizeToArrayBuffer(b) {
    if (b == null) return null;
    if (isArrayBufferLike(b)) return b;
    if (ArrayBuffer.isView(b)) return b.buffer;
    return null;
  }
  function buildTransferList(arrays) {
    const list = [];
    const seen = new Set();
    for (const arr of arrays) {
      for (const b of arr) {
        const ab = normalizeToArrayBuffer(b);
        if (!isArrayBufferLike(ab) || seen.has(ab)) continue;
        seen.add(ab);
        list.push(ab);
      }
    }
    return list;
  }

  function postChunksToWorker(worker, videoChunks, audioChunks, subtitlePayload) {
    const msg = {
      subtitles: subtitlePayload ? subtitlePayload.cues : null,
      subtitleLang: subtitlePayload ? subtitlePayload.langIso : 'und',
      subtitleTrackName: subtitlePayload ? subtitlePayload.trackName : 'Transcript'
    };

    if (_transferablesSupported !== false) {
      try {
        const videoBufs = videoChunks.map(normalizeToArrayBuffer);
        const audioBufs = audioChunks.map(normalizeToArrayBuffer);
        const transferList = buildTransferList([videoBufs, audioBufs]);
        worker.postMessage(Object.assign({ video: videoBufs, audio: audioBufs }, msg), transferList);
        _transferablesSupported = true;
        return;
      } catch (_) {
        _transferablesSupported = false;
      }
    }
    const videoBufs = videoChunks.map(b => b.slice(0));
    const audioBufs = audioChunks.map(b => b.slice(0));
    worker.postMessage(Object.assign({ video: videoBufs, audio: audioBufs }, msg));
  }

  async function muxTracks(videoChunks, audioChunks, onProgress, subtitlePayload) {
    const workerUrl = await getMuxWorkerUrl();
    return await new Promise((resolve, reject) => {
      const worker = new Worker(workerUrl);
      worker.onmessage = (event) => {
        const msg = event.data;
        if (msg.progress) {
          const phaseMap = {
            muxing: t('videoStatusMuxing'),
            building: t('videoStatusBuildingMp4'),
            subtitles: t('videoStatusAddingSubtitles')
          };
          onProgress(msg.progress.done, msg.progress.total, phaseMap[msg.progress.phase] || t('videoStatusMuxing'));
        } else if (msg.error) {
          worker.terminate();
          reject(new Error(msg.error));
        } else if (msg.result) {
          worker.terminate();
          resolve(msg.result);
        }
      };
      worker.onerror = (e) => {
        worker.terminate();
        reject(new Error(e.message || 'mux-worker crashed'));
      };

      try {
        postChunksToWorker(worker, videoChunks, audioChunks, subtitlePayload);
      } catch (error) {
        worker.terminate();
        reject(error);
      }
    });
  }

  async function finishVideoDownload(allTracks, format, filename, onProgress, signal, subtitlePayload) {
    const videoTrack = allTracks.find(tr => tr.type === 'video' || tr.type === 'muxed');
    const audioTrack = allTracks.find(tr => tr.type === 'audio');

    let tracksToDownload, isSeparate = false, audioMissing = false;

    if (format === 'video-audio') {
      if (!audioTrack || allTracks.length === 1) {
        if (videoTrack && videoTrack.type !== 'muxed') audioMissing = true;
        tracksToDownload = [videoTrack || allTracks[0]];
      } else {
        tracksToDownload = [videoTrack, audioTrack].filter(Boolean);
        isSeparate = tracksToDownload.length > 1;
      }
    } else if (format === 'audio-m4a') {
      tracksToDownload = [audioTrack || allTracks[0]];
    } else if (format === 'video-only') {
      tracksToDownload = [videoTrack || allTracks[0]];
    } else {
      throw new Error('Unsupported format: ' + format);
    }

    const safeFilename = sanitizeFilename(filename) || 'video';
    const trackData = await downloadDashSegments(tracksToDownload, onProgress, signal);

    if (isSeparate) {
      const muxed = await muxTracks(trackData[0], trackData[1], onProgress, subtitlePayload);
      downloadFileBlob(muxed, safeFilename + '.mp4');
      onProgress(1, 1, t('videoStatusComplete'));
    } else {
      const ext = format === 'audio-m4a' ? '.m4a' : '.mp4';
      downloadFileBlob(trackData[0], safeFilename + ext);
      onProgress(1, 1, t('videoStatusComplete'));
    }

    const hasSubtitles = !!(subtitlePayload && subtitlePayload.cues && subtitlePayload.cues.length);
    return { subtitlesAdded: isSeparate && hasSubtitles, audioMissing };
  }

  async function triggerBrowserVideoDownload(format, filename, onProgress, signal, subtitlePayload) {
    onProgress(0, 1, t('videoStatusFetchingManifest'));
    const resp = await fetch(videoManifestUrl, mediaCdnFetchInit(videoManifestUrl, { signal }));
    if (!resp.ok) throw new Error(`Manifest HTTP ${resp.status}`);
    const xmlText = await resp.text();

    onProgress(0, 1, t('videoStatusParsingManifest'));
    const allTracks = parseDashManifest(xmlText, videoManifestUrl);
    if (!allTracks.length) throw new Error('No tracks found in manifest');

    if (hasHardDrmScheme(xmlText)) {
      const err = new Error('DRM_PROTECTED');
      err.isDrm = true;
      throw err;
    }

    return finishVideoDownload(allTracks, format, filename, onProgress, signal, subtitlePayload);
  }

  function buildTranscodeTracks() {
    if (!transcodeSession || !transcodeDecryptKey) return [];
    const enc = { scheme: 'aes-128-cbc', keyBytes: transcodeDecryptKey.keyBytes, iv: transcodeDecryptKey.iv };
    const tracks = [];
    for (const [name, tr] of Object.entries(transcodeSession.tracks)) {
      if (!tr.initUrl || !tr.sampleSegmentUrl) continue;
      const wsd = Number(tr.wsd), ppd = Number(tr.ppd), ppst = Number(tr.ppst || 0);
      if (!(wsd > 0) || !(ppd > 0)) continue;
      const count = Math.ceil((ppd - ppst) / wsd);
      const segments = [];
      for (let i = 0; i < count; i++) {
        const u = new URL(tr.sampleSegmentUrl);
        u.searchParams.set('segmentTime', String(ppst + i * wsd));
        segments.push(u.toString());
      }
      tracks.push({
        type: name,
        mimeType: name === 'audio' ? 'audio/mp4' : 'video/mp4',
        initUrl: tr.initUrl,
        segments,
        encryption: enc
      });
    }
    return tracks;
  }

  async function waitForTranscodeAudio(timeoutMs, signal) {
    const start = Date.now();
    while (Date.now() - start < timeoutMs) {
      const session = buildTranscodeSession(transcodeUrlsFromPerformance());
      if (session) transcodeSession = session;
      if (hasTranscodeTrack(transcodeSession, 'audio')) return true;
      await abortableSleep(250, signal);
    }
    return false;
  }

  async function triggerTranscodeVideoDownload(format, filename, onProgress, signal, subtitlePayload) {
    if (format === 'video-audio' && !hasTranscodeTrack(transcodeSession, 'audio')) {
      onProgress(0, 1, t('videoStatusWaitingAudio'));
      await waitForTranscodeAudio(5000, signal);
    }
    onProgress(0, 1, t('videoStatusPreparingSegments'));
    const allTracks = buildTranscodeTracks();
    if (!allTracks.length) {
      throw new Error(t('videoErrorSessionNotReady'));
    }
    return finishVideoDownload(allTracks, format, filename, onProgress, signal, subtitlePayload);
  }

  async function startVideoDownload(format, filename, onProgress, signal, subtitlePayload) {
    if (videoManifestUrl) {
      return triggerBrowserVideoDownload(format, filename, onProgress, signal, subtitlePayload);
    }
    return triggerTranscodeVideoDownload(format, filename, onProgress, signal, subtitlePayload);
  }

  // ============================================================================
  // Video Modal (with optional Bing-translated / bilingual embedded subtitles)
  // ============================================================================
  function handleVideoDownloadClick(event, format) {
    event.preventDefault();
    event.stopPropagation();

    if (!videoManifestUrl && transcodeSession) {
      if (!transcodeDecryptKey) {
        requestTranscriptContext();
        alert(t('videoAlertKeyLoading'));
        return;
      }
      showVideoModal(format);
      return;
    }

    if (!videoManifestUrl) {
      alert(t('videoAlertManifestMissing'));
      return;
    }

    showVideoModal(format);
  }

  function createVideoModal() {
    const existing = document.getElementById('omdVideoModal');
    if (existing) existing.remove();

    const modal = document.createElement('div');
    modal.id = 'omdVideoModal';

    const autoFilename = sanitizeFilename(getDefaultBaseName()) || 'video';
    const subTargetLang = videoSubtitlesTargetLang || getEffectiveTargetLang();
    videoSubtitlesTargetLang = subTargetLang;

    const formats = [
      { id: 'video-audio', title: t('videoFormatVideoAudio'), badge: '.mp4', icon: '&#127916;' },
      { id: 'audio-m4a',   title: t('videoFormatAudioM4a'),   badge: '.m4a', icon: '&#127925;' },
      { id: 'video-only',  title: t('videoFormatVideoOnly'),  badge: '.mp4', icon: '&#127910;' }
    ];

    modal.innerHTML = `
      <div class="omd-modal-content omd-video-modal-content">
        <div class="omd-modal-header">
          <h2>${escapeHtml(t('videoModalTitle'))}</h2>
          <button type="button" class="omd-modal-close" id="omdVideoClose">&times;</button>
        </div>

        <div class="omd-filename-section">
          <label for="omdVideoFilename" class="omd-filename-label">
            <span>${escapeHtml(t('filenameLabel'))}</span>
          </label>
          <div class="omd-filename-input-wrap">
            <input type="text" id="omdVideoFilename" class="omd-filename-input"
              placeholder="${escapeHtml(t('filenamePlaceholder'))}"
              value="${escapeHtml(autoFilename)}" />
          </div>
        </div>

        <div class="omd-video-cards">
          ${formats.map(f => `
            <div class="omd-video-card" data-format="${f.id}">
              <div class="omd-video-card-icon">${f.icon}</div>
              <h3>${escapeHtml(f.title)} <span class="omd-format-badge">${f.badge}</span></h3>
            </div>
          `).join('')}
        </div>

        <div class="omd-video-subtitles-box">
          <label class="omd-toggle omd-video-subtitles-toggle">
            <input type="checkbox" id="omdVideoSubtitlesToggle" />
            <span>${escapeHtml(t('videoSubtitlesToggle'))}</span>
            <span class="omd-video-subtitles-hint" id="omdVideoSubtitlesHint"></span>
          </label>

          <div class="omd-video-sub-options" id="omdVideoSubOptions" hidden>
            <label for="omdVideoSubMode">${escapeHtml(t('videoSubtitlesModeLabel'))}</label>
            <select id="omdVideoSubMode" class="omd-select">
              <option value="original"${videoSubtitlesMode === 'original' ? ' selected' : ''}>${escapeHtml(t('videoSubtitlesModeOriginal'))}</option>
              <option value="translated"${videoSubtitlesMode === 'translated' ? ' selected' : ''}>${escapeHtml(t('videoSubtitlesModeTranslated'))}</option>
              <option value="bilingual"${videoSubtitlesMode === 'bilingual' ? ' selected' : ''}>${escapeHtml(t('videoSubtitlesModeBilingual'))}</option>
            </select>
            <select id="omdVideoSubLang" class="omd-select" ${videoSubtitlesMode === 'original' ? 'hidden' : ''}>
              ${renderLanguageOptions(false, subTargetLang)}
            </select>
          </div>
        </div>

        <div class="omd-video-progress-section" id="omdVideoProgressSection" style="display: none;">
          <div class="omd-progress-track">
            <div class="omd-progress-bar" id="omdVideoProgressBar"></div>
          </div>
          <div class="omd-status-text" id="omdVideoStatus"></div>
        </div>

        <div class="omd-parallel-row">
          <label for="omdParallelSelect" class="omd-parallel-label">${escapeHtml(t('videoParallelLabel'))}</label>
          <select id="omdParallelSelect" class="omd-select">
            ${VIDEO_CONCURRENCY_OPTIONS.map(n => `<option value="${n}"${n === videoDownloadConcurrency ? ' selected' : ''}>${n}</option>`).join('')}
          </select>
          <span class="omd-parallel-hint">${escapeHtml(t('videoParallelHint'))}</span>
        </div>

        <div class="omd-modal-actions">
          <a class="omd-modal-credit" href="${PROJECT_GITHUB_URL}" target="_blank" rel="noopener noreferrer">
            ${GITHUB_SVG}<span>${escapeHtml(t('modalFooterCredit', PROJECT_AUTHOR))}</span>
          </a>
          <div class="omd-modal-actions-right">
            <button type="button" class="omd-btn omd-btn-cancel" id="omdVideoCancel">${escapeHtml(t('btnClose'))}</button>
            <button type="button" class="omd-btn omd-btn-video" id="omdVideoActionBtn" disabled>${escapeHtml(t('btnDownload'))}</button>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modal);

    const filenameInput = modal.querySelector('#omdVideoFilename');
    const dlCards = modal.querySelectorAll('.omd-video-card');
    const dlBtn = modal.querySelector('#omdVideoActionBtn');
    const closeBtn = modal.querySelector('#omdVideoCancel');
    const subToggle = modal.querySelector('#omdVideoSubtitlesToggle');
    const subHint = modal.querySelector('#omdVideoSubtitlesHint');
    const subOptionsRow = modal.querySelector('#omdVideoSubOptions');
    const subModeSel = modal.querySelector('#omdVideoSubMode');
    const subLangSel = modal.querySelector('#omdVideoSubLang');
    const parallelSel = modal.querySelector('#omdParallelSelect');

    filenameInput.addEventListener('blur', (e) => {
      e.target.value = sanitizeFilename(e.target.value);
    });

    let abortController = null;
    let selectedBrowserFormat = 'video-audio';

    function downloadLabel() {
      const f = formats.find(x => x.id === selectedBrowserFormat);
      return f ? t('btnDownloadVideoFormat', f.title) : t('btnDownload');
    }

    function renderSubtitlesToggle() {
      const noTranscript = !!(gFileTranscriptContext && gFileTranscriptContext.hasTranscripts === false);
      subToggle.disabled = noTranscript || selectedBrowserFormat !== 'video-audio';
      subToggle.checked = videoSubtitles && !subToggle.disabled;
      subOptionsRow.hidden = !subToggle.checked;
      subLangSel.hidden = subModeSel.value === 'original';

      subHint.textContent = noTranscript
        ? t('videoSubtitlesHintNoTranscript')
        : selectedBrowserFormat !== 'video-audio'
          ? t('videoSubtitlesHintVideoAudioOnly')
          : t('videoSubtitlesHintDefault');
    }

    dlCards.forEach(card => {
      card.addEventListener('click', () => {
        dlCards.forEach(c => c.classList.remove('selected'));
        card.classList.add('selected');
        selectedBrowserFormat = card.getAttribute('data-format');
        dlBtn.disabled = false;
        dlBtn.textContent = downloadLabel();
        renderSubtitlesToggle();
      });
    });

    const defaultCard = modal.querySelector('.omd-video-card[data-format="video-audio"]');
    if (defaultCard) {
      defaultCard.classList.add('selected');
      dlBtn.disabled = false;
      dlBtn.textContent = downloadLabel();
    }

    subToggle.addEventListener('change', () => {
      videoSubtitles = subToggle.checked;
      persistSync({ videoSubtitles });
      renderSubtitlesToggle();
    });

    subModeSel.addEventListener('change', () => {
      videoSubtitlesMode = subModeSel.value;
      subLangSel.hidden = videoSubtitlesMode === 'original';
      persistSync({ videoSubtitlesMode });
    });

    subLangSel.addEventListener('change', () => {
      videoSubtitlesTargetLang = subLangSel.value;
      persistSync({ defaultTargetLang: videoSubtitlesTargetLang });
    });

    parallelSel.addEventListener('change', () => {
      const n = parseInt(parallelSel.value, 10);
      if (VIDEO_CONCURRENCY_OPTIONS.includes(n)) {
        videoDownloadConcurrency = n;
        persistSync({ videoDownloadConcurrency: n });
      }
    });

    renderSubtitlesToggle();

    dlBtn.addEventListener('click', async () => {
      if (!selectedBrowserFormat) return;
      if (abortController) {
        abortController.abort();
        return;
      }

      const filename = filenameInput.value.trim() || 'video';
      const withSubtitles = subToggle.checked;
      abortController = new AbortController();
      dlBtn.textContent = t('btnCancelDownload');
      dlBtn.classList.add('cancelling');
      closeBtn.hidden = true;
      dlCards.forEach(c => { c.style.pointerEvents = 'none'; c.style.opacity = '0.6'; });
      subToggle.disabled = true;

      const section = modal.querySelector('#omdVideoProgressSection');
      const bar = modal.querySelector('#omdVideoProgressBar');
      const status = modal.querySelector('#omdVideoStatus');
      section.style.display = '';
      bar.className = 'omd-progress-bar';
      bar.style.width = '0%';
      status.className = 'omd-status-text';
      status.textContent = '';

      try {
        let subtitlePayload = null;
        if (withSubtitles) {
          status.textContent = t('videoStatusFetchingTranscript');
          try {
            const json = await loadTranscriptForSubtitles();
            if (json) {
              let trState = null;
              let langIso = 'und';
              let trackName = 'Transcript';

              if (videoSubtitlesMode !== 'original') {
                const { entries } = parseTranscriptEntries(json);
                const texts = entries.map(e => e.text || '');
                const trRes = await TRANSLATOR.translateTexts(texts, {
                  from: 'auto',
                  to: videoSubtitlesTargetLang,
                  cacheId: transcriptUrl || 'current',
                  signal: abortController.signal,
                  onProgress: (done, total) => {
                    bar.style.width = `${total > 0 ? Math.round((done / total) * 100) : 0}%`;
                    status.textContent = t('videoStatusTranslatingSubtitles', [done, total]);
                  }
                });
                trState = {
                  enabled: true,
                  texts: trRes.texts,
                  to: videoSubtitlesTargetLang,
                  mode: videoSubtitlesMode === 'bilingual' ? 'bilingual-orig-top' : 'translated'
                };
                langIso = TRANSLATOR.getLanguageMeta(videoSubtitlesTargetLang).iso639_2 || 'und';
                trackName = `Subtitles (${videoSubtitlesTargetLang})`;
              }

              const cues = convertJSONToSubtitleCues(json, trState);
              if (cues.length) {
                subtitlePayload = { cues, langIso, trackName };
              }
            }
          } catch (e) {
            if (e && e.name === 'AbortError') throw e;
            console.warn('[OneMeetDown] Subtitle preparation warning:', e);
          }
        }

        const result = await startVideoDownload(
          selectedBrowserFormat,
          filename,
          (done, total, text) => {
            bar.style.width = (total > 0 ? Math.round((done / total) * 100) : 0) + '%';
            status.textContent = text || '';
          },
          abortController.signal,
          subtitlePayload
        );

        bar.style.width = '100%';
        bar.classList.add('complete');
        status.className = 'omd-status-text success';

        if (result.audioMissing) {
          status.textContent = withSubtitles
            ? t('videoStatusCompleteNoAudioOrSubtitles')
            : t('videoStatusCompleteNoAudio');
        } else if (!withSubtitles) {
          status.textContent = t('videoStatusComplete');
        } else if (result.subtitlesAdded) {
          status.textContent = t('videoStatusCompleteWithSubtitles');
        } else {
          status.textContent = subtitlePayload
            ? t('videoStatusCompleteSubtitlesFailed')
            : t('videoStatusCompleteNoTranscript');
        }
      } catch (err) {
        if (err && err.name === 'AbortError') {
          status.textContent = t('videoStatusCancelled');
        } else if (err && err.isDrm) {
          status.className = 'omd-status-text error';
          status.textContent = t('videoStatusDrmBlocked');
          bar.classList.add('error');
          showDrmWarning();
        } else {
          let msg = (err && err.message) ? err.message : String(err);
          if (err && err.name === 'TypeError' && /failed to fetch/i.test(msg)) {
            msg = t('videoErrorCors');
          }
          status.className = 'omd-status-text error';
          status.textContent = t('errorPrefix', msg);
          bar.classList.add('error');
        }
      } finally {
        abortController = null;
        dlBtn.textContent = downloadLabel();
        dlBtn.classList.remove('cancelling');
        closeBtn.hidden = false;
        dlCards.forEach(c => { c.style.pointerEvents = ''; c.style.opacity = ''; });
        renderSubtitlesToggle();
      }
    });

    function closeModal() {
      if (abortController) {
        abortController.abort();
        abortController = null;
      }
      modal.classList.remove('show');
    }

    modal.querySelector('#omdVideoClose').addEventListener('click', closeModal);
    closeBtn.addEventListener('click', closeModal);
    modal.addEventListener('click', (e) => { if (e.target === modal) closeModal(); });

    return modal;
  }

  function showVideoModal(format) {
    const modal = createVideoModal();
    if (format) modal.querySelector(`.omd-video-card[data-format="${format}"]`)?.click();
    modal.classList.add('show');
  }

  // ============================================================================
  // Warning Overlays (DRM & No Transcript)
  // ============================================================================
  function showDrmWarning() {
    let overlay = document.getElementById('omdDrmOverlay');
    if (overlay) overlay.remove();

    overlay = document.createElement('div');
    overlay.id = 'omdDrmOverlay';
    overlay.innerHTML = `
      <div class="omd-alert-dialog drm" role="alertdialog">
        <div class="omd-alert-icon" aria-hidden="true">&#128274;</div>
        <h2>${escapeHtml(t('drmTitle'))}</h2>
        <p>${escapeHtml(t('drmBody1'))}</p>
        <p><strong>${escapeHtml(t('drmBody2'))}</strong></p>
        <p>${escapeHtml(t('drmBody3'))}</p>
        <div class="omd-alert-actions">
          <button type="button" class="omd-btn" id="omdDrmDismiss">${escapeHtml(t('btnOk'))}</button>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);
    const dismiss = () => overlay.classList.remove('show');
    overlay.querySelector('#omdDrmDismiss').addEventListener('click', dismiss);
    overlay.addEventListener('click', (e) => { if (e.target === overlay) dismiss(); });
    overlay.classList.add('show');
  }

  function showNoTranscriptWarning(status) {
    let overlay = document.getElementById('omdNoTranscriptOverlay');
    if (overlay) overlay.remove();

    overlay = document.createElement('div');
    overlay.id = 'omdNoTranscriptOverlay';

    const bodyHtml = status === 'none'
      ? `
        <h2>${escapeHtml(t('noTranscriptTitleNone'))}</h2>
        <p>${escapeHtml(t('noTranscriptBodyNone1'))}</p>
        <p><strong>${escapeHtml(t('noTranscriptBodyNoneReasons'))}</strong></p>
        <ul>
          <li>${escapeHtml(t('noTranscriptBodyNoneR1'))}</li>
          <li>${escapeHtml(t('noTranscriptBodyNoneR2'))}</li>
          <li>${escapeHtml(t('noTranscriptBodyNoneR3'))}</li>
        </ul>
        <p>${escapeHtml(t('noTranscriptBodyNoneEnd'))}</p>
      `
      : `
        <h2>${escapeHtml(t('noTranscriptTitleUnknown'))}</h2>
        <p>${escapeHtml(t('noTranscriptBodyUnknown1'))}</p>
        <p><strong>${escapeHtml(t('noTranscriptBodyUnknownHint'))}</strong></p>
        <ul>
          <li>${escapeHtml(t('noTranscriptBodyUnknownS1'))}</li>
          <li>${escapeHtml(t('noTranscriptBodyUnknownS2'))}</li>
          <li>${escapeHtml(t('noTranscriptBodyUnknownS3'))}</li>
        </ul>
      `;

    overlay.innerHTML = `
      <div class="omd-alert-dialog info" role="alertdialog">
        <div class="omd-alert-icon" aria-hidden="true">&#128172;</div>
        ${bodyHtml}
        <div class="omd-alert-actions">
          <button type="button" class="omd-btn" id="omdNoTxDismiss">${escapeHtml(t('btnOk'))}</button>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);
    const dismiss = () => overlay.classList.remove('show');
    overlay.querySelector('#omdNoTxDismiss').addEventListener('click', dismiss);
    overlay.addEventListener('click', (e) => { if (e.target === overlay) dismiss(); });
    overlay.classList.add('show');
  }

  // ============================================================================
  // Legacy Button, Command-Bar Menu, and Floating Top Bar
  // ============================================================================
  function injectLegacyTranscriptButton() {
    const disabledButton = document.querySelector('#downloadTranscript');
    if (!disabledButton) return false;
    if (document.querySelector('#omdCustomDownloadTranscript')) return true;

    if (!document.querySelector('#omd-legacy-btn-styles')) {
      const style = document.createElement('style');
      style.id = 'omd-legacy-btn-styles';
      style.textContent = `
        #downloadTranscript { display: none !important; }
        #omdCustomDownloadTranscript {
          background: linear-gradient(135deg, #5b67e0 0%, #764ba2 100%) !important;
          color: #fff !important;
          border: none !important;
          cursor: pointer !important;
        }
        #omdCustomDownloadTranscript:hover {
          filter: brightness(1.06) !important;
        }
        #omdCustomDownloadTranscript .ms-Button-icon,
        #omdCustomDownloadTranscript .ms-Button-label,
        #omdCustomDownloadTranscript .ms-Button-menuIcon {
          color: #fff !important;
        }
      `;
      document.head.appendChild(style);
    }

    const parentContainer = disabledButton.closest('.ms-OverflowSet-item');
    if (!parentContainer || !parentContainer.parentElement) return false;

    const newContainer = parentContainer.cloneNode(true);
    const newButton = newContainer.querySelector('button');
    if (!newButton) return false;

    newButton.id = 'omdCustomDownloadTranscript';
    newButton.classList.remove('is-disabled');
    newButton.setAttribute('aria-disabled', 'false');
    newButton.setAttribute('aria-label', t('legacyDownloadTranscript'));

    const labelSpan = newButton.querySelector('.ms-Button-label');
    if (labelSpan) labelSpan.textContent = t('legacyDownloadTranscript');

    const tooltip = newContainer.querySelector('#transcriptDownloadDisableTooltip');
    if (tooltip) tooltip.remove();

    newButton.addEventListener('click', handleTranscriptClick);
    parentContainer.parentElement.insertBefore(newContainer, parentContainer.nextSibling);
    return true;
  }

  function isLightColor(cssColor) {
    const m = String(cssColor).match(/\d+(\.\d+)?/g);
    if (!m || m.length < 3) return false;
    return (0.299 * m[0] + 0.587 * m[1] + 0.114 * m[2]) / 255 > 0.5;
  }

  let downloadMenuEl = null;

  function buildDownloadMenu() {
    if (downloadMenuEl) downloadMenuEl.remove();
    const items = [
      { action: 'video-audio', label: t('menuVideoAudio'), hint: '.mp4', icon: 'video' },
      { action: 'audio-m4a',   label: t('menuAudioOnly'),  hint: '.m4a', icon: 'audio' },
      { action: 'video-only',  label: t('menuVideoOnly'),  hint: '.mp4', icon: 'video' },
      { action: 'transcript',  label: t('menuTranscript'), hint: '.vtt / .srt / .txt', icon: 'transcript', sep: true }
    ];

    const menu = document.createElement('div');
    menu.id = 'omdDownloadMenu';
    menu.setAttribute('role', 'menu');
    menu.setAttribute('aria-labelledby', 'omdCustomDownloadMenu');
    menu.hidden = true;
    menu.innerHTML = items.map(item => `
      ${item.sep ? '<div class="omd-menu-separator" role="separator"></div>' : ''}
      <button type="button" role="menuitem" class="omd-menu-item" data-action="${item.action}">
        <span class="omd-menu-icon">${MENU_ICONS[item.icon]}</span>
        <span>${escapeHtml(item.label)}</span>
        <span class="omd-menu-hint">${escapeHtml(item.hint)}</span>
      </button>
    `).join('');

    menu.addEventListener('click', (e) => {
      const item = e.target.closest('.omd-menu-item');
      if (!item) return;
      closeDownloadMenu();
      const action = item.getAttribute('data-action');
      if (action === 'transcript') handleTranscriptClick(e);
      else handleVideoDownloadClick(e, action);
    });

    menu.addEventListener('keydown', (e) => {
      const btns = [...menu.querySelectorAll('.omd-menu-item')];
      const idx = btns.indexOf(document.activeElement);
      if (e.key === 'ArrowDown') btns[(idx + 1) % btns.length].focus();
      else if (e.key === 'ArrowUp') btns[(idx - 1 + btns.length) % btns.length].focus();
      else if (e.key === 'Escape') {
        closeDownloadMenu();
        document.getElementById('omdCustomDownloadMenu')?.focus();
      } else if (e.key === 'Tab') {
        closeDownloadMenu();
        return;
      } else {
        return;
      }
      e.preventDefault();
    });

    document.body.appendChild(menu);
    downloadMenuEl = menu;
    return menu;
  }

  function openDownloadMenu(focusFirst) {
    const btn = document.getElementById('omdCustomDownloadMenu');
    if (!btn) return;
    if (!downloadMenuEl || !document.body.contains(downloadMenuEl)) buildDownloadMenu();

    const rect = btn.getBoundingClientRect();
    downloadMenuEl.setAttribute('data-omd-theme', btn.getAttribute('data-omd-theme') || 'light');
    downloadMenuEl.style.left = Math.round(rect.left) + 'px';
    downloadMenuEl.style.top = Math.round(rect.bottom + 4) + 'px';
    downloadMenuEl.hidden = false;
    btn.setAttribute('aria-expanded', 'true');
    if (focusFirst) downloadMenuEl.querySelector('.omd-menu-item')?.focus();

    document.addEventListener('mousedown', onPointerOutsideMenu, true);
    window.addEventListener('resize', closeDownloadMenu);
    window.addEventListener('scroll', closeDownloadMenu);
  }

  function closeDownloadMenu() {
    if (!downloadMenuEl || downloadMenuEl.hidden) return;
    downloadMenuEl.hidden = true;
    const btn = document.getElementById('omdCustomDownloadMenu');
    if (btn) btn.setAttribute('aria-expanded', 'false');
    document.removeEventListener('mousedown', onPointerOutsideMenu, true);
    window.removeEventListener('resize', closeDownloadMenu);
    window.removeEventListener('scroll', closeDownloadMenu);
  }

  function onPointerOutsideMenu(e) {
    if (downloadMenuEl && (downloadMenuEl.contains(e.target) || e.target.closest('#omdCustomDownloadMenu'))) return;
    closeDownloadMenu();
  }

  function injectDownloadMenu() {
    if (document.querySelector('#omdCustomDownloadMenu')) return true;
    if (!isLikelyVideoPage()) return true;

    const commandBar = document.querySelector('.ms-CommandBar-primaryCommand');
    if (!commandBar) return false;
    const templateItem = commandBar.querySelector('.ms-OverflowSet-item');
    if (!templateItem) return false;

    const newContainer = document.createElement('div');
    newContainer.className = templateItem.className;
    newContainer.setAttribute('role', 'none');

    const labelled = commandBar.querySelector('.ms-OverflowSet-item button .ms-Button-label');
    const nativeButton = (labelled && labelled.closest('button')) || templateItem.querySelector('button');

    const btn = document.createElement('button');
    btn.type = 'button';
    btn.id = 'omdCustomDownloadMenu';
    btn.className = nativeButton
      ? nativeButton.className.split(/\s+/).filter(c => c && !/^is-/.test(c)).join(' ')
      : 'omd-cmd-fallback';
    btn.setAttribute('role', 'menuitem');
    btn.setAttribute('aria-haspopup', 'menu');
    btn.setAttribute('aria-expanded', 'false');
    btn.innerHTML = `<span class="omd-cmd-icon">${DL_SVG}</span><span class="omd-cmd-label">${escapeHtml(t('menuDownload'))}</span><span class="omd-cmd-chevron">${CHEVRON_SVG}</span>`;
    btn.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopPropagation();
      if (downloadMenuEl && !downloadMenuEl.hidden) closeDownloadMenu();
      else openDownloadMenu(e.detail === 0);
    });
    btn.addEventListener('keydown', (e) => {
      if (e.key === 'ArrowDown') { e.preventDefault(); openDownloadMenu(true); }
    });

    newContainer.appendChild(btn);
    commandBar.appendChild(newContainer);
    btn.setAttribute('data-omd-theme', isLightColor(getComputedStyle(btn).color) ? 'dark' : 'light');
    return true;
  }

  function injectFloatingWidget() {
    if (document.getElementById('omdFloatingWidget')) return true;
    if (!document.body) return false;

    if (!document.querySelector('#omd-floating-styles')) {
      const style = document.createElement('style');
      style.id = 'omd-floating-styles';
      style.textContent = `
        #omdFloatingWidget {
          position: fixed;
          top: 0;
          left: 0;
          right: 0;
          z-index: 2147483600;
          display: flex;
          flex-direction: row;
          justify-content: flex-end;
          align-items: center;
          gap: 8px;
          padding: 6px 16px;
          background: rgba(24, 24, 28, 0.92);
          backdrop-filter: blur(8px);
          -webkit-backdrop-filter: blur(8px);
          border-bottom: 1px solid rgba(255, 255, 255, 0.08);
          box-shadow: 0 1px 4px rgba(0, 0, 0, 0.25);
          font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'PingFang SC', 'Microsoft YaHei', sans-serif;
        }
        .omd-floating-env {
          margin-right: auto;
          font-size: 11px;
          font-weight: 600;
          color: rgba(255, 255, 255, 0.72);
          letter-spacing: 0.2px;
        }
        .omd-floating-btn {
          display: inline-flex;
          align-items: center;
          gap: 8px;
          padding: 6px 14px 6px 10px;
          border-radius: 6px;
          border: 1px solid rgba(255, 255, 255, 0.22);
          color: #fff;
          font-size: 13px;
          font-weight: 600;
          cursor: pointer;
          box-shadow: 0 1px 3px rgba(0, 0, 0, 0.2);
          transition: transform 0.12s ease, filter 0.12s ease, opacity 0.15s ease;
          height: 30px;
        }
        .omd-floating-btn:hover { transform: translateY(-1px); filter: brightness(1.07); }
        .omd-floating-btn:active { transform: translateY(0); }
        .omd-floating-btn[data-feature="transcript"] {
          background: linear-gradient(135deg, #5b67e0 0%, #764ba2 100%);
        }
        .omd-floating-btn[data-feature="video"] {
          background: linear-gradient(135deg, #e74c3c 0%, #c0392b 100%);
        }
        .omd-floating-btn[data-state="waiting"] {
          opacity: 0.58;
          cursor: progress;
        }
        .omd-floating-btn .omd-dl-arrow {
          display: inline-flex;
          align-items: center;
          justify-content: center;
          width: 20px;
          height: 20px;
          border-radius: 4px;
          background: rgba(255, 255, 255, 0.2);
        }
        .omd-floating-btn .omd-dl-arrow svg {
          width: 12px;
          height: 12px;
          fill: #fff;
        }
        .omd-floating-btn .omd-dl-label { white-space: nowrap; }
      `;
      document.head.appendChild(style);
    }

    const widget = document.createElement('div');
    widget.id = 'omdFloatingWidget';
    const envLabel = is21VianetHost(window.location.hostname) ? t('popupEnv21Vianet') : t('popupEnvGlobal');
    widget.innerHTML = `
      <span class="omd-floating-env">OneMeetDown · ${escapeHtml(envLabel)}</span>
      <button class="omd-floating-btn" data-feature="transcript" data-state="waiting" type="button">
        <span class="omd-dl-arrow">${DL_SVG}</span><span class="omd-dl-label">${escapeHtml(t('floatingDownloadTranscript'))}</span>
      </button>
      <button class="omd-floating-btn" data-feature="video" data-state="waiting" type="button">
        <span class="omd-dl-arrow">${DL_SVG}</span><span class="omd-dl-label">${escapeHtml(t('floatingDownloadVideo'))}</span>
      </button>
    `;
    document.body.appendChild(widget);

    widget.querySelector('[data-feature="transcript"]').addEventListener('click', handleTranscriptClick);
    widget.querySelector('[data-feature="video"]').addEventListener('click', handleVideoDownloadClick);

    updateFloatingWidgetState();
    return true;
  }

  function refreshInjectedLabels() {
    const widget = document.getElementById('omdFloatingWidget');
    if (widget) {
      const envSpan = widget.querySelector('.omd-floating-env');
      if (envSpan) {
        const envLabel = is21VianetHost(window.location.hostname) ? t('popupEnv21Vianet') : t('popupEnvGlobal');
        envSpan.textContent = `OneMeetDown · ${envLabel}`;
      }
      const tLabel = widget.querySelector('[data-feature="transcript"] .omd-dl-label');
      if (tLabel) tLabel.textContent = t('floatingDownloadTranscript');
      const vLabel = widget.querySelector('[data-feature="video"] .omd-dl-label');
      if (vLabel) vLabel.textContent = t('floatingDownloadVideo');
    }
    const cmdLabel = document.querySelector('#omdCustomDownloadMenu .omd-cmd-label');
    if (cmdLabel) cmdLabel.textContent = t('menuDownload');
    if (downloadMenuEl) {
      const wasHidden = downloadMenuEl.hidden;
      buildDownloadMenu();
      downloadMenuEl.hidden = wasHidden;
    }
    const legacyLabel = document.querySelector('#omdCustomDownloadTranscript .ms-Button-label');
    if (legacyLabel) legacyLabel.textContent = t('legacyDownloadTranscript');
    updateFloatingWidgetState();
  }

  let _lastReportedStatusSig = null;
  function reportPageStatus() {
    if (typeof chrome === 'undefined' || !chrome.runtime || typeof chrome.runtime.sendMessage !== 'function') return;
    const isVideo = isLikelyVideoPage();
    const env = is21VianetHost(window.location.hostname) ? '21vianet' : 'global';
    const hasVideo = !!(videoManifestUrl || transcodeSession);
    const hasTranscript = !!transcriptUrl;
    const sig = `${isVideo}|${env}|${hasVideo}|${hasTranscript}`;
    if (sig === _lastReportedStatusSig) return;
    _lastReportedStatusSig = sig;
    try {
      chrome.runtime.sendMessage({
        type: 'OMD_PAGE_STATUS',
        isVideoPage: isVideo,
        env,
        hasVideo,
        hasTranscript
      }, () => { /* ignore runtime.lastError */ void chrome.runtime.lastError; });
    } catch (_) { /* ignore */ }
  }

  function updateFloatingWidgetState() {
    reportPageStatus();
    const widget = document.getElementById('omdFloatingWidget');
    if (!widget) return;

    const tBtn = widget.querySelector('[data-feature="transcript"]');
    const vBtn = widget.querySelector('[data-feature="video"]');
    const onVideoPage = isLikelyVideoPage();
    let anyVisible = false;

    if (tBtn) {
      const legacyTranscript = document.querySelector('#omdCustomDownloadTranscript, #omdCustomDownloadMenu');
      const show = !legacyTranscript && onVideoPage;
      tBtn.style.display = show ? '' : 'none';
      if (show) anyVisible = true;
      tBtn.setAttribute('data-state', transcriptUrl ? 'ready' : 'waiting');
      tBtn.title = transcriptUrl ? t('floatingTranscriptReady') : t('floatingTranscriptWaiting');
    }

    if (vBtn) {
      const legacyVideo = document.querySelector('#omdCustomDownloadMenu');
      const show = !legacyVideo && onVideoPage;
      vBtn.style.display = show ? '' : 'none';
      if (show) anyVisible = true;
      const videoReady = !!(videoManifestUrl || transcodeSession);
      vBtn.setAttribute('data-state', videoReady ? 'ready' : 'waiting');
      vBtn.title = videoReady ? t('floatingVideoReady') : t('floatingVideoWaiting');
    }

    widget.style.display = anyVisible ? '' : 'none';
    if (anyVisible) {
      const h = widget.offsetHeight || 44;
      document.body.style.paddingTop = h + 'px';
    } else {
      document.body.style.paddingTop = '';
    }
  }

  // ============================================================================
  // Initialization
  // ============================================================================
  let __omdInitDone = false;
  let __omdWatchdogId = null;

  async function initialize() {
    if (__omdInitDone) return;
    __omdInitDone = true;

    if (I18N) {
      await I18N.init();
      I18N.onChange(() => refreshInjectedLabels());
    }

    requestTranscriptContext();

    if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.sync) {
      chrome.storage.sync.get([
        'defaultFormat',
        'videoDownloadConcurrency',
        'filenameSuffixes',
        'transcriptOptions',
        'videoSubtitles',
        'videoSubtitlesMode',
        'defaultTargetLang',
        'translateEnabled',
        'translateSourceLang',
        'translateOutputMode'
      ], (res) => {
        if (res.defaultFormat && TRANSCRIPT_FORMATS[res.defaultFormat]) {
          selectedFormat = res.defaultFormat;
        }
        const savedConc = parseInt(res.videoDownloadConcurrency, 10);
        if (VIDEO_CONCURRENCY_OPTIONS.includes(savedConc)) videoDownloadConcurrency = savedConc;
        videoSubtitles = res.videoSubtitles === true;
        if (['original', 'translated', 'bilingual'].includes(res.videoSubtitlesMode)) {
          videoSubtitlesMode = res.videoSubtitlesMode;
        }
        if (typeof res.defaultTargetLang === 'string' && res.defaultTargetLang) {
          defaultTargetLang = res.defaultTargetLang;
          translateTargetLang = res.defaultTargetLang;
          videoSubtitlesTargetLang = res.defaultTargetLang;
        }
        translateEnabled = res.translateEnabled === true;
        if (typeof res.translateSourceLang === 'string') translateSourceLang = res.translateSourceLang;
        if (['translated', 'bilingual-orig-top', 'bilingual-trans-top'].includes(res.translateOutputMode)) {
          translateOutputMode = res.translateOutputMode;
        }
        if (res.filenameSuffixes && typeof res.filenameSuffixes === 'object' && !Array.isArray(res.filenameSuffixes)) {
          filenameSuffixOverrides = res.filenameSuffixes;
        }
        if (res.transcriptOptions && typeof res.transcriptOptions === 'object') {
          for (const k of Object.keys(transcriptOptions)) {
            transcriptOptions[k] = res.transcriptOptions[k] === true;
          }
        }
      });

      if (chrome.storage.onChanged) {
        chrome.storage.onChanged.addListener((changes, area) => {
          if (area === 'sync' && changes.defaultTargetLang && changes.defaultTargetLang.newValue) {
            defaultTargetLang = changes.defaultTargetLang.newValue;
            translateTargetLang = defaultTargetLang;
            videoSubtitlesTargetLang = defaultTargetLang;
          }
        });
      }
    }

    injectFloatingWidget();
    startTranscodeCapture();

    let transcriptDone = injectLegacyTranscriptButton();
    let videoDone = injectDownloadMenu();
    updateFloatingWidgetState();

    if (!(transcriptDone && videoDone) && document.body) {
      const observer = new MutationObserver(() => {
        if (!document.getElementById('omdFloatingWidget')) injectFloatingWidget();
        if (!transcriptDone) transcriptDone = injectLegacyTranscriptButton();
        if (!videoDone) videoDone = injectDownloadMenu();
        updateFloatingWidgetState();
        if (transcriptDone && videoDone) observer.disconnect();
      });
      observer.observe(document.body, { childList: true, subtree: true });
      setTimeout(() => observer.disconnect(), 30000);
    }

    if (__omdWatchdogId !== null) clearInterval(__omdWatchdogId);
    __omdWatchdogId = setInterval(() => {
      if (!document.getElementById('omdFloatingWidget')) injectFloatingWidget();
      else updateFloatingWidgetState();
    }, 2000);
  }

  // Expose pure helpers for automated unit testing when explicitly requested
  if (typeof globalThis !== 'undefined' && globalThis.__OMD_ENABLE_TEST_EXPORTS) {
    globalThis.__OMD_TEST_EXPORTS = {
      is21VianetHost,
      isLikelyVideoPage,
      rewriteMcasTranscriptUrl,
      sanitizeFilename,
      timeToSeconds,
      secondsToVTT,
      secondsToSRT,
      secondsToClock,
      convertJSONToVTT,
      convertJSONToSRT,
      convertJSONToGrouped,
      convertJSONWithTranslation,
      convertJSONToSubtitleCues,
      parseDashManifest,
      hasHardDrmScheme
    };
    return;
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', initialize);
  } else {
    initialize();
  }
  window.addEventListener('load', () => setTimeout(initialize, 1000));
})();
