// Standalone About page controller for OneMeetDown
'use strict';

(async function() {
  const I18N = window.OMD_I18N;
  const manifest = chrome.runtime.getManifest();
  const versionText = 'v' + manifest.version;
  const authorName = manifest.author || 'ituff';
  const repoUrl = manifest.homepage_url || 'https://github.com/ituff/OneMeetDown';

  document.getElementById('versionBadge').textContent = versionText;
  document.getElementById('versionValue').textContent = `${versionText} (Manifest V${manifest.manifest_version})`;

  const authorLink = document.getElementById('authorLink');
  authorLink.textContent = authorName;
  authorLink.href = `https://github.com/${encodeURIComponent(authorName)}`;

  const repoLink = document.getElementById('repoLink');
  repoLink.textContent = repoUrl;
  repoLink.href = repoUrl;

  await I18N.init();

  const langSelect = document.getElementById('aboutLangSelect');

  function render() {
    document.title = I18N.t('aboutPageTitle');
    document.querySelectorAll('[data-i18n]').forEach(el => {
      el.textContent = I18N.t(el.getAttribute('data-i18n'));
    });
  }

  chrome.storage.sync.get(['uiLanguage'], (res) => {
    langSelect.value = res.uiLanguage || 'auto';
    render();
  });

  langSelect.addEventListener('change', async () => {
    const val = langSelect.value;
    chrome.storage.sync.set({ uiLanguage: val });
    await I18N.setLocalePreference(val);
    render();
  });

  I18N.onChange(() => render());
})();
