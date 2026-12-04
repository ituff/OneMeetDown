import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const srcDir = path.join(rootDir, 'src');

let passed = 0;
let failed = 0;

async function test(name, fn) {
  try {
    await fn();
    passed++;
    console.log(`  PASS  ${name}`);
  } catch (err) {
    failed++;
    console.error(`  FAIL  ${name}`);
    console.error(`        ${err && err.stack ? err.stack : err}`);
  }
}

console.log('\n=== OneMeetDown Automated Test Suite ===\n');

// 1. Manifest & file structure tests
await test('manifest.json is valid MV3 and references existing files', () => {
  const manifest = JSON.parse(fs.readFileSync(path.join(srcDir, 'manifest.json'), 'utf8'));
  assert.equal(manifest.manifest_version, 3);
  assert.equal(manifest.author, 'ituff');
  assert.equal(manifest.homepage_url, 'https://github.com/ituff/OneMeetDown');
  assert.equal(manifest.default_locale, 'en');
  assert.equal(manifest.background.service_worker, 'background.js');
  assert.ok(fs.existsSync(path.join(srcDir, manifest.background.service_worker)));
  assert.equal(manifest.options_ui?.page, 'about.html');
  assert.ok(fs.existsSync(path.join(srcDir, 'about.html')), 'Missing about.html');
  assert.ok(fs.existsSync(path.join(srcDir, 'about.js')), 'Missing about.js');
  assert.ok(fs.existsSync(path.join(srcDir, 'assets', 'wechat-qrcode.png')), 'Missing WeChat QR asset');

  // Verify icons exist
  for (const iconPath of Object.values(manifest.icons)) {
    assert.ok(fs.existsSync(path.join(srcDir, iconPath)), `Missing icon: ${iconPath}`);
  }

  // Verify content script files exist
  for (const cs of manifest.content_scripts) {
    for (const f of [...(cs.js || []), ...(cs.css || [])]) {
      assert.ok(fs.existsSync(path.join(srcDir, f)), `Missing content_script asset: ${f}`);
    }
  }

  // Verify web_accessible_resources exist
  for (const war of manifest.web_accessible_resources) {
    for (const res of war.resources) {
      assert.ok(fs.existsSync(path.join(srcDir, res)), `Missing web_accessible_resource: ${res}`);
    }
  }

  // Verify Global + 21Vianet + Bing permissions
  const perms = manifest.host_permissions;
  assert.ok(perms.includes('https://*.sharepoint.com/*'), 'Missing Global SharePoint');
  assert.ok(perms.includes('https://teams.microsoft.com/*'), 'Missing Global Teams');
  assert.ok(perms.includes('https://*.sharepoint.cn/*'), 'Missing 21Vianet SharePoint');
  assert.ok(perms.includes('https://teams.microsoftonline.cn/*'), 'Missing 21Vianet Teams');
  assert.ok(perms.includes('https://edge.microsoft.com/*'), 'Missing Edge Bing Translate host');
  assert.ok(perms.includes('https://www.bing.com/*'), 'Missing Bing Web Translate host');
  assert.ok(!manifest.permissions.includes('cookies'), 'Must not request cookies permission');
});

// 2. i18n Locale completeness & placeholder parity across all 4 languages
await test('All 4 _locales (en, zh_CN, ja, de) have identical keys and matching placeholders', () => {
  const locales = ['en', 'zh_CN', 'ja', 'de'];
  const dicts = {};
  for (const loc of locales) {
    const file = path.join(srcDir, '_locales', loc, 'messages.json');
    assert.ok(fs.existsSync(file), `Missing locale file: ${loc}`);
    dicts[loc] = JSON.parse(fs.readFileSync(file, 'utf8'));
  }

  const baseKeys = Object.keys(dicts.en).sort();
  assert.ok(baseKeys.length > 80, `Expected >80 i18n keys, got ${baseKeys.length}`);

  for (const loc of locales) {
    const keys = Object.keys(dicts[loc]).sort();
    assert.deepEqual(keys, baseKeys, `Key mismatch in locale ${loc}`);
    for (const k of baseKeys) {
      const msg = dicts[loc][k].message;
      assert.equal(typeof msg, 'string', `${loc}.${k} must be a string`);
      assert.ok(msg.trim().length > 0, `${loc}.${k} must not be empty`);

      // Check $1, $2, $3 placeholder parity against en
      const enPlaceholders = [...new Set((dicts.en[k].message.match(/\$\d+/g) || []))].sort();
      const locPlaceholders = [...new Set((msg.match(/\$\d+/g) || []))].sort();
      assert.deepEqual(locPlaceholders, enPlaceholders, `Placeholder mismatch at ${loc}.${k}`);
    }
  }
});

// 3. Load i18n.js, translator.js, and content.js in a lightweight VM sandbox for unit testing
function loadExtensionSandbox() {
  const sandbox = {
    console,
    URL,
    URLSearchParams,
    setTimeout,
    clearTimeout,
    setInterval,
    clearInterval,
    AbortController,
    Uint8Array,
    ArrayBuffer,
    TextEncoder,
    TextDecoder,
    __OMD_ENABLE_TEST_EXPORTS: true,
    window: null,
    document: {
      readyState: 'complete',
      title: 'Weekly Product Sync',
      createElement: () => ({ textContent: '', innerHTML: '' }),
      addEventListener: () => {}
    },
    navigator: { language: 'zh-CN' }
  };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;
  sandbox.addEventListener = () => {};
  sandbox.postMessage = () => {};
  vm.createContext(sandbox);

  for (const file of ['i18n.js', 'translator.js', 'content.js']) {
    const code = fs.readFileSync(path.join(srcDir, file), 'utf8');
    vm.runInContext(code, sandbox, { filename: file });
  }
  return sandbox;
}

const sb = loadExtensionSandbox();
const I18N = sb.OMD_I18N;
const TRANSLATOR = sb.OMD_TRANSLATOR;
const CORE = sb.__OMD_TEST_EXPORTS;

await test('i18n.js normalizes browser locales for zh_CN, en, ja, de', () => {
  assert.equal(I18N.normalizeLocale('zh-CN'), 'zh_CN');
  assert.equal(I18N.normalizeLocale('zh-Hans-CN'), 'zh_CN');
  assert.equal(I18N.normalizeLocale('ja-JP'), 'ja');
  assert.equal(I18N.normalizeLocale('de-DE'), 'de');
  assert.equal(I18N.normalizeLocale('en-US'), 'en');
  assert.equal(I18N.normalizeLocale('fr-FR'), 'en');
});

await test('21Vianet & International domain detection and MCAS URL rewriting', () => {
  assert.equal(CORE.is21VianetHost('contoso-my.sharepoint.cn'), true);
  assert.equal(CORE.is21VianetHost('teams.microsoftonline.cn'), true);
  assert.equal(CORE.is21VianetHost('teams.microsoft.cn'), true);
  assert.equal(CORE.is21VianetHost('contoso-my.sharepoint.com'), false);
  assert.equal(CORE.is21VianetHost('teams.microsoft.com'), false);

  assert.equal(CORE.isLikelyVideoPage({ hostname: 'contoso.sharepoint.cn', pathname: '/personal/u/_layouts/15/stream.aspx', search: '' }, false), true);
  assert.equal(CORE.isLikelyVideoPage({ hostname: 'teams.microsoftonline.cn', pathname: '/v2/', search: '' }, true), true);
  assert.equal(CORE.isLikelyVideoPage({ hostname: 'teams.microsoftonline.cn', pathname: '/v2/', search: '' }, false), false);
  assert.equal(CORE.isLikelyVideoPage({ hostname: 'teams.cloud.microsoft', pathname: '/recap', search: '' }, true), true);
  assert.equal(CORE.isLikelyVideoPage({ hostname: 'contoso.sharepoint.com', pathname: '/sites/team/SitePages/Home.aspx', search: '' }, false), false);

  assert.equal(
    CORE.rewriteMcasTranscriptUrl('https://contoso.sharepoint.cn/api/transcript?format=json', 'contoso.sharepoint.cn.mcas.ms'),
    'https://contoso.sharepoint.cn.mcas.ms/api/transcript?format=json'
  );
  assert.equal(
    CORE.rewriteMcasTranscriptUrl('https://contoso.sharepoint.com/api/transcript?format=json', 'contoso.sharepoint.com.mcas.ms'),
    'https://contoso.sharepoint.com.mcas.ms/api/transcript?format=json'
  );
});

await test('Unicode filename sanitizer preserves CJK, Japanese, German and strips illegal chars', () => {
  assert.equal(CORE.sanitizeFilename('产品评审会: 2026/Q4?'), '产品评审会_ 2026_Q4_');
  assert.equal(CORE.sanitizeFilename('日本語ミーティング_録画'), '日本語ミーティング_録画');
  assert.equal(CORE.sanitizeFilename('Projektbesprechung Übersicht <Final>'), 'Projektbesprechung Übersicht _Final_');
});

await test('Transcript formatters (VTT, SRT, Grouped TXT, JSON, Subtitle Cues) support original & bilingual translation', () => {
  const sampleJson = JSON.stringify({
    entries: [
      { id: '1', startOffset: '00:00:01.200', endOffset: '00:00:04.500', speakerDisplayName: 'Alice', text: 'Hello everyone.' },
      { id: '2', startOffset: '00:00:05.000', endOffset: '00:00:08.100', speakerDisplayName: 'Alice', text: 'Welcome to the sync.' },
      { id: '3', startOffset: '00:00:09.000', endOffset: '00:00:12.000', speakerDisplayName: 'Bob', text: 'Thanks Alice.' }
    ]
  });

  const trState = {
    enabled: true,
    from: 'en',
    to: 'zh-Hans',
    mode: 'bilingual-orig-top',
    texts: ['大家好。', '欢迎参加同步会议。', '谢谢 Alice。']
  };

  const vtt = CORE.convertJSONToVTT(sampleJson, { vttSpeakerNames: true }, trState);
  assert.ok(vtt.startsWith('WEBVTT\n\n'));
  assert.ok(vtt.includes('00:00:01.200 --> 00:00:04.500'));
  assert.ok(vtt.includes('<v Alice>Alice: Hello everyone.\n大家好。'));

  const srt = CORE.convertJSONToSRT(sampleJson, { vttSpeakerNames: false }, { ...trState, mode: 'translated' });
  assert.ok(srt.includes('00:00:01,200 --> 00:00:04,500'));
  assert.ok(srt.includes('大家好。'));
  assert.ok(!srt.includes('Hello everyone.'));

  const grouped = CORE.convertJSONToGrouped(sampleJson, { groupedTimestamps: true }, trState);
  assert.ok(grouped.includes('[00:00:01] Alice: Hello everyone. Welcome to the sync.\n大家好。 欢迎参加同步会议。'));
  assert.ok(grouped.includes('[00:00:09] Bob: Thanks Alice.\n谢谢 Alice。'));

  const jsonOut = JSON.parse(CORE.convertJSONWithTranslation(sampleJson, trState));
  assert.equal(jsonOut.translationMeta.targetLanguage, 'zh-Hans');
  assert.equal(jsonOut.entries[0].translatedText, '大家好。');

  const cues = CORE.convertJSONToSubtitleCues(sampleJson, trState);
  assert.equal(cues.length, 3);
  assert.equal(cues[0].start, 1.2);
  assert.equal(cues[0].text, 'Alice: Hello everyone.\n大家好。');
});

await test('DRM detection distinguishes hard DRM from DASH-SEA AES-128-CBC', () => {
  const seaXml = `<MPD><AdaptationSet><ContentProtection schemeIdUri="urn:mpeg:dash:sea:2012"/></AdaptationSet></MPD>`;
  const widevineXml = `<MPD><AdaptationSet><ContentProtection schemeIdUri="urn:uuid:edef8ba9-79d6-4ace-a3c8-27dcd51d21ed"/></AdaptationSet></MPD>`;
  assert.equal(CORE.hasHardDrmScheme(seaXml), false);
  assert.equal(CORE.hasHardDrmScheme(widevineXml), true);
});

await test('Translator batching, caching, and cancellation work accurately', async () => {
  const texts = ['Hello', '', '   ', 'World', 'Meeting'];
  const batches = TRANSLATOR.buildBatches(texts, 2, 1000);
  assert.equal(batches.length, 2);
  assert.deepEqual(Array.from(batches[0].indices), [0, 3]);
  assert.deepEqual(Array.from(batches[1].indices), [4]);

  let calls = 0;
  const mockTransport = async (batchTexts) => {
    calls++;
    return { translations: batchTexts.map(s => `[TR:${s}]`), detectedLanguage: 'en' };
  };

  TRANSLATOR.clearCache();
  const res1 = await TRANSLATOR.translateTexts(texts, {
    from: 'auto', to: 'zh-Hans', cacheId: 'test1', batchTransport: mockTransport
  });
  assert.equal(res1.fromCache, false);
  assert.deepEqual(Array.from(res1.texts), ['[TR:Hello]', '', '', '[TR:World]', '[TR:Meeting]']);
  assert.equal(calls, 1);

  const res2 = await TRANSLATOR.translateTexts(texts, {
    from: 'auto', to: 'zh-Hans', cacheId: 'test1', batchTransport: mockTransport
  });
  assert.equal(res2.fromCache, true);
  assert.equal(calls, 1);

  // Cancellation check
  const ac = new AbortController();
  ac.abort();
  await assert.rejects(
    TRANSLATOR.translateTexts(texts, {
      from: 'auto', to: 'ja', cacheId: 'test-cancel', signal: ac.signal, batchTransport: mockTransport
    }),
    (err) => err && err.name === 'AbortError'
  );
});

await test('Live Bing/Edge free translation API translates en -> zh-Hans, ja, de', async () => {
  const sample = ['Good morning, let us begin the Teams meeting.'];
  for (const target of ['zh-Hans', 'ja', 'de']) {
    const resp = await fetch(
      `https://edge.microsoft.com/translate/translatetext?from=&to=${encodeURIComponent(target)}`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json; charset=utf-8' },
        body: JSON.stringify(sample)
      }
    );
    assert.equal(resp.status, 200, `Edge translate returned ${resp.status} for ${target}`);
    const data = await resp.json();
    const out = data?.[0]?.translations?.[0]?.text;
    assert.ok(typeof out === 'string' && out.length > 0, `Empty translation for ${target}`);
    console.log(`        [Live Bing -> ${target}] ${out}`);
  }
});

console.log(`\nResults: ${passed} passed, ${failed} failed.\n`);
if (failed > 0) process.exit(1);
