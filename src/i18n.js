// Shared i18n helper for OneMeetDown (content scripts & popup)
// Supports Chrome/Edge _locales with runtime language switching across:
//   zh_CN (Simplified Chinese), en (English), ja (Japanese), de (German)
(function(global) {
  'use strict';

  const SUPPORTED_LOCALES = ['zh_CN', 'en', 'ja', 'de'];
  const LOCALE_LABELS = {
    zh_CN: '简体中文',
    en: 'English',
    ja: '日本語',
    de: 'Deutsch'
  };

  // Map UI locale -> default Bing Translator target language code
  const LOCALE_TO_BING_LANG = {
    zh_CN: 'zh-Hans',
    en: 'en',
    ja: 'ja',
    de: 'de'
  };

  const cache = {};
  let activeLocale = 'en';
  let userPreference = 'auto'; // 'auto' | 'zh_CN' | 'en' | 'ja' | 'de'
  let readyPromise = null;
  const changeListeners = new Set();

  function normalizeLocale(raw) {
    if (!raw) return 'en';
    const lower = String(raw).toLowerCase().replace('-', '_');
    if (lower.startsWith('zh')) return 'zh_CN';
    if (lower.startsWith('ja')) return 'ja';
    if (lower.startsWith('de')) return 'de';
    return 'en';
  }

  function detectBrowserLocale() {
    try {
      if (typeof chrome !== 'undefined' && chrome.i18n && typeof chrome.i18n.getUILanguage === 'function') {
        return normalizeLocale(chrome.i18n.getUILanguage());
      }
    } catch (_) { /* ignore */ }
    if (typeof navigator !== 'undefined' && navigator.language) {
      return normalizeLocale(navigator.language);
    }
    return 'en';
  }

  async function loadMessages(locale) {
    const loc = SUPPORTED_LOCALES.includes(locale) ? locale : 'en';
    if (cache[loc]) return cache[loc];
    try {
      if (typeof chrome !== 'undefined' && chrome.runtime && typeof chrome.runtime.getURL === 'function') {
        const url = chrome.runtime.getURL(`_locales/${loc}/messages.json`);
        const resp = await fetch(url);
        if (resp.ok) {
          const json = await resp.json();
          cache[loc] = json;
          return json;
        }
      }
    } catch (e) {
      console.debug('[OneMeetDown] Failed to load locale file:', loc, e);
    }
    return null;
  }

  function formatSubstitutions(template, substitutions) {
    if (!substitutions || substitutions.length === 0) return template;
    const arr = Array.isArray(substitutions) ? substitutions : [substitutions];
    return template.replace(/\$(\d+)/g, (match, num) => {
      const idx = parseInt(num, 10) - 1;
      return idx >= 0 && idx < arr.length && arr[idx] !== undefined && arr[idx] !== null
        ? String(arr[idx])
        : match;
    });
  }

  function t(key, substitutions) {
    const dict = cache[activeLocale] || cache.en;
    if (dict && dict[key] && typeof dict[key].message === 'string') {
      return formatSubstitutions(dict[key].message, substitutions);
    }
    try {
      if (typeof chrome !== 'undefined' && chrome.i18n && typeof chrome.i18n.getMessage === 'function') {
        const subArr = substitutions == null
          ? undefined
          : (Array.isArray(substitutions) ? substitutions.map(String) : [String(substitutions)]);
        const msg = chrome.i18n.getMessage(key, subArr);
        if (msg) return msg;
      }
    } catch (_) { /* ignore */ }
    return key;
  }

  async function setLocalePreference(pref) {
    userPreference = SUPPORTED_LOCALES.includes(pref) ? pref : 'auto';
    const resolved = userPreference === 'auto' ? detectBrowserLocale() : userPreference;
    await Promise.all([loadMessages('en'), loadMessages(resolved)]);
    activeLocale = resolved;
    for (const fn of changeListeners) {
      try { fn(activeLocale, userPreference); } catch (_) { /* ignore */ }
    }
    return activeLocale;
  }

  function init() {
    if (readyPromise) return readyPromise;
    readyPromise = new Promise((resolve) => {
      const finish = async (pref) => {
        await setLocalePreference(pref || 'auto');
        resolve(activeLocale);
      };

      if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.sync) {
        chrome.storage.sync.get(['uiLanguage'], (res) => {
          finish(res && res.uiLanguage ? res.uiLanguage : 'auto');
        });
        if (chrome.storage.onChanged) {
          chrome.storage.onChanged.addListener((changes, area) => {
            if (area === 'sync' && changes.uiLanguage) {
              setLocalePreference(changes.uiLanguage.newValue || 'auto');
            }
          });
        }
      } else {
        finish('auto');
      }
    });
    return readyPromise;
  }

  function getActiveLocale() {
    return activeLocale;
  }

  function getPreference() {
    return userPreference;
  }

  function getDefaultBingTargetLang() {
    return LOCALE_TO_BING_LANG[activeLocale] || 'en';
  }

  function onChange(fn) {
    if (typeof fn === 'function') changeListeners.add(fn);
    return () => changeListeners.delete(fn);
  }

  const api = {
    SUPPORTED_LOCALES,
    LOCALE_LABELS,
    LOCALE_TO_BING_LANG,
    normalizeLocale,
    detectBrowserLocale,
    init,
    t,
    setLocalePreference,
    getActiveLocale,
    getPreference,
    getDefaultBingTargetLang,
    onChange
  };

  global.OMD_I18N = api;
})(typeof window !== 'undefined' ? window : globalThis);
