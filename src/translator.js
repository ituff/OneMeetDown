// Subtitle translation orchestrator for OneMeetDown
// Handles batching, caching, progress reporting, cancellation, and bilingual formatting.
(function(global) {
  'use strict';

  const BING_LANGUAGES = [
    { code: 'zh-Hans', i18nKey: 'lang_zh_Hans', iso639_2: 'zho' },
    { code: 'zh-Hant', i18nKey: 'lang_zh_Hant', iso639_2: 'zho' },
    { code: 'en',      i18nKey: 'lang_en',      iso639_2: 'eng' },
    { code: 'ja',      i18nKey: 'lang_ja',      iso639_2: 'jpn' },
    { code: 'de',      i18nKey: 'lang_de',      iso639_2: 'deu' },
    { code: 'ko',      i18nKey: 'lang_ko',      iso639_2: 'kor' },
    { code: 'fr',      i18nKey: 'lang_fr',      iso639_2: 'fra' },
    { code: 'es',      i18nKey: 'lang_es',      iso639_2: 'spa' },
    { code: 'pt',      i18nKey: 'lang_pt',      iso639_2: 'por' },
    { code: 'ru',      i18nKey: 'lang_ru',      iso639_2: 'rus' },
    { code: 'it',      i18nKey: 'lang_it',      iso639_2: 'ita' },
    { code: 'ar',      i18nKey: 'lang_ar',      iso639_2: 'ara' },
    { code: 'nl',      i18nKey: 'lang_nl',      iso639_2: 'nld' },
    { code: 'pl',      i18nKey: 'lang_pl',      iso639_2: 'pol' },
    { code: 'vi',      i18nKey: 'lang_vi',      iso639_2: 'vie' },
    { code: 'th',      i18nKey: 'lang_th',      iso639_2: 'tha' }
  ];

  const MAX_BATCH_ITEMS = 20;
  const MAX_BATCH_CHARS = 3200;

  // In-memory cache: key -> { texts: string[], detectedLanguage: string|null, targetLang: string }
  const translationCache = new Map();

  function getLanguageMeta(code) {
    return BING_LANGUAGES.find(l => l.code === code) || { code, i18nKey: null, iso639_2: 'und' };
  }

  function getCacheKey(cacheId, from, to) {
    return `${cacheId || 'default'}::${from || 'auto'}::${to}`;
  }

  function getCachedTranslation(cacheId, from, to) {
    return translationCache.get(getCacheKey(cacheId, from, to)) || null;
  }

  function clearCache() {
    translationCache.clear();
  }

  // Split indexed non-empty texts into safe batches for Bing free API
  function buildBatches(texts, maxItems = MAX_BATCH_ITEMS, maxChars = MAX_BATCH_CHARS) {
    const batches = [];
    let current = { indices: [], texts: [], charCount: 0 };

    for (let i = 0; i < texts.length; i++) {
      const raw = typeof texts[i] === 'string' ? texts[i] : '';
      const trimmed = raw.trim();
      if (!trimmed) continue;

      const len = trimmed.length;
      if (current.texts.length > 0 && (current.texts.length >= maxItems || current.charCount + len > maxChars)) {
        batches.push(current);
        current = { indices: [], texts: [], charCount: 0 };
      }

      current.indices.push(i);
      current.texts.push(trimmed);
      current.charCount += len;
    }

    if (current.texts.length > 0) {
      batches.push(current);
    }
    return batches;
  }

  function sendTranslateBatchMessage(texts, from, to) {
    return new Promise((resolve, reject) => {
      if (typeof chrome === 'undefined' || !chrome.runtime || typeof chrome.runtime.sendMessage !== 'function') {
        reject(new Error('Extension runtime messaging is unavailable'));
        return;
      }
      chrome.runtime.sendMessage(
        { type: 'OMD_BING_TRANSLATE', texts, from, to },
        (response) => {
          if (chrome.runtime.lastError) {
            reject(new Error(chrome.runtime.lastError.message || 'Background worker error'));
            return;
          }
          if (!response || !response.ok) {
            reject(new Error((response && response.error) || 'Translation failed'));
            return;
          }
          resolve(response);
        }
      );
    });
  }

  async function translateTexts(texts, options = {}) {
    const {
      from = 'auto',
      to = 'zh-Hans',
      cacheId = 'default',
      forceRefresh = false,
      onProgress = null,
      signal = null,
      batchTransport = sendTranslateBatchMessage
    } = options;

    const key = getCacheKey(cacheId, from, to);
    if (!forceRefresh && translationCache.has(key)) {
      const cached = translationCache.get(key);
      if (cached.texts.length === texts.length) {
        if (onProgress) onProgress(texts.length, texts.length);
        return { ...cached, fromCache: true };
      }
    }

    const resultTexts = new Array(texts.length).fill('');
    const batches = buildBatches(texts);
    const totalTranslatable = batches.reduce((sum, b) => sum + b.texts.length, 0);
    let completed = 0;
    let detectedLanguage = null;

    if (onProgress) onProgress(0, totalTranslatable);

    for (const batch of batches) {
      if (signal && signal.aborted) {
        throw Object.assign(new Error('Cancelled'), { name: 'AbortError' });
      }

      const res = await batchTransport(batch.texts, from === 'auto' ? '' : from, to);

      if (signal && signal.aborted) {
        throw Object.assign(new Error('Cancelled'), { name: 'AbortError' });
      }

      if (!detectedLanguage && res.detectedLanguage) {
        detectedLanguage = res.detectedLanguage;
      }
      for (let j = 0; j < batch.indices.length; j++) {
        resultTexts[batch.indices[j]] = res.translations[j] != null ? res.translations[j] : batch.texts[j];
      }
      completed += batch.texts.length;
      if (onProgress) onProgress(completed, totalTranslatable);
    }

    const record = { texts: resultTexts, detectedLanguage, targetLang: to };
    translationCache.set(key, record);
    return { ...record, fromCache: false };
  }

  // Format a single cue text according to output mode:
  //   'original' | 'translated' | 'bilingual-orig-top' | 'bilingual-trans-top'
  function combineText(original, translated, mode, separator = '\n') {
    const orig = (original || '').trim();
    const trans = (translated || '').trim();
    if (!trans || mode === 'original') return orig;
    if (!orig || mode === 'translated') return trans;
    if (orig === trans) return orig;
    if (mode === 'bilingual-trans-top') {
      return `${trans}${separator}${orig}`;
    }
    return `${orig}${separator}${trans}`;
  }

  const api = {
    BING_LANGUAGES,
    getLanguageMeta,
    getCachedTranslation,
    clearCache,
    buildBatches,
    translateTexts,
    combineText
  };

  global.OMD_TRANSLATOR = api;
})(typeof window !== 'undefined' ? window : globalThis);
