// Toolbar popup controller for OneMeetDown
'use strict';

(async function() {
  const I18N = window.OMD_I18N;
  const TRANSLATOR = window.OMD_TRANSLATOR;

  const manifest = chrome.runtime.getManifest();
  const versionStr = 'v' + manifest.version;
  const authorName = manifest.author || 'ituff';
  const repoUrl = manifest.homepage_url || 'https://github.com/ituff/OneMeetDown';

  document.getElementById('version').textContent = versionStr;
  document.getElementById('aboutVersionVal').textContent = `${versionStr} (MV${manifest.manifest_version})`;
  const aboutAuthorLink = document.getElementById('aboutAuthorLink');
  aboutAuthorLink.textContent = authorName;
  aboutAuthorLink.href = `https://github.com/${encodeURIComponent(authorName)}`;
  const aboutRepoLink = document.getElementById('aboutRepoLink');
  aboutRepoLink.href = repoUrl;
  aboutRepoLink.textContent = repoUrl.replace(/^https?:\/\/github\.com\//i, '');

  await I18N.init();

  const uiLangSelect = document.getElementById('uiLangSelect');
  const targetLangSelect = document.getElementById('defaultTargetLangSelect');
  const statusEl = document.getElementById('pageStatus');
  const statusTextEl = document.getElementById('pageStatusText');
  const authorTextEl = document.getElementById('authorText');

  const tabBtnHome = document.getElementById('tabBtnHome');
  const tabBtnAbout = document.getElementById('tabBtnAbout');
  const panelHome = document.getElementById('panelHome');
  const panelAbout = document.getElementById('panelAbout');
  const openAboutPageBtn = document.getElementById('openAboutPageBtn');

  let savedTargetLang = null;

  function switchTab(tab) {
    const isAbout = tab === 'about';
    tabBtnHome.classList.toggle('active', !isAbout);
    tabBtnAbout.classList.toggle('active', isAbout);
    tabBtnHome.setAttribute('aria-selected', String(!isAbout));
    tabBtnAbout.setAttribute('aria-selected', String(isAbout));
    panelHome.hidden = isAbout;
    panelAbout.hidden = !isAbout;
  }

  tabBtnHome.addEventListener('click', () => switchTab('home'));
  tabBtnAbout.addEventListener('click', () => switchTab('about'));

  openAboutPageBtn.addEventListener('click', () => {
    const url = chrome.runtime.getURL('about.html');
    if (chrome.tabs && typeof chrome.tabs.create === 'function') {
      chrome.tabs.create({ url });
    } else {
      window.open(url, '_blank', 'noopener,noreferrer');
    }
  });

  function renderTranslations() {
    document.title = I18N.t('popupTitle');
    document.querySelectorAll('[data-i18n]').forEach(el => {
      const key = el.getAttribute('data-i18n');
      el.textContent = I18N.t(key);
    });
    authorTextEl.textContent = I18N.t('popupAuthorLabel', authorName);

    const activeTarget = savedTargetLang || I18N.getDefaultBingTargetLang();
    targetLangSelect.innerHTML = TRANSLATOR.BING_LANGUAGES.map(lang => {
      const label = lang.i18nKey ? I18N.t(lang.i18nKey) : lang.code;
      return `<option value="${lang.code}"${lang.code === activeTarget ? ' selected' : ''}>${label}</option>`;
    }).join('');

    updateActiveTabStatus();
  }

  function detectTabEnv(urlStr) {
    if (!urlStr) return null;
    try {
      const host = new URL(urlStr).hostname.toLowerCase();
      if (/(?:^|\.)(?:sharepoint\.cn|sharepoint\.cn\.mcas\.ms|teams\.microsoftonline\.cn|teams\.microsoft\.cn)$/.test(host)) {
        return '21vianet';
      }
      if (/(?:^|\.)(?:sharepoint\.com|sharepoint\.com\.mcas\.ms|teams\.microsoft\.com|teams\.cloud\.microsoft|teams\.live\.com)$/.test(host)) {
        return 'global';
      }
    } catch (_) { /* ignore */ }
    return null;
  }

  function setStatus(mode, text) {
    statusEl.classList.remove('active', 'standby');
    if (mode === 'active') statusEl.classList.add('active');
    else if (mode === 'standby') statusEl.classList.add('standby');
    statusTextEl.textContent = text;
  }

  function updateActiveTabStatus() {
    if (!chrome.tabs || typeof chrome.tabs.query !== 'function') {
      setStatus('dormant', I18N.t('popupStatusUnsupported'));
      return;
    }
    chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
      const tab = tabs && tabs[0];
      const urlEnv = detectTabEnv(tab && tab.url);

      if (tab && typeof tab.id === 'number' && chrome.runtime && typeof chrome.runtime.sendMessage === 'function') {
        chrome.runtime.sendMessage({ type: 'OMD_GET_TAB_STATUS', tabId: tab.id }, (resp) => {
          void chrome.runtime.lastError;
          const st = resp && resp.state;
          const env = (st && st.env) || urlEnv;
          const envLabel = env === '21vianet' ? I18N.t('popupEnv21Vianet') : I18N.t('popupEnvGlobal');

          if (st && st.isVideoPage) {
            setStatus('active', I18N.t('popupStatusReady', envLabel));
          } else if (env) {
            setStatus('standby', I18N.t('popupStatusStandby', envLabel));
          } else {
            setStatus('dormant', I18N.t('popupStatusUnsupported'));
          }
        });
      } else if (urlEnv) {
        const envLabel = urlEnv === '21vianet' ? I18N.t('popupEnv21Vianet') : I18N.t('popupEnvGlobal');
        setStatus('standby', I18N.t('popupStatusStandby', envLabel));
      } else {
        setStatus('dormant', I18N.t('popupStatusUnsupported'));
      }
    });
  }

  chrome.storage.sync.get(['uiLanguage', 'defaultTargetLang'], (res) => {
    uiLangSelect.value = res.uiLanguage || 'auto';
    if (res.defaultTargetLang) savedTargetLang = res.defaultTargetLang;
    renderTranslations();
  });

  uiLangSelect.addEventListener('change', async () => {
    const val = uiLangSelect.value;
    chrome.storage.sync.set({ uiLanguage: val });
    await I18N.setLocalePreference(val);
    renderTranslations();
  });

  targetLangSelect.addEventListener('change', () => {
    savedTargetLang = targetLangSelect.value;
    chrome.storage.sync.set({ defaultTargetLang: savedTargetLang });
  });
})();
