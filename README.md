<p align="center">
  <img src="docs/images/hero-banner.png" alt="OneMeetDown Banner" width="100%" />
</p>

<p align="center">
  <strong>English</strong> | <a href="README.zh-CN.md">简体中文</a>
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Manifest-V3-5b67e0?style=flat-square" alt="Manifest V3" />
  <img src="https://img.shields.io/badge/Browsers-Chrome%20%7C%20Edge-0078d4?style=flat-square" alt="Chrome & Edge" />
  <img src="https://img.shields.io/badge/Teams%20Cloud-Global%20%2B%2021Vianet%20(CN)-10b981?style=flat-square" alt="Global + 21Vianet" />
  <img src="https://img.shields.io/badge/i18n-ZH%20%7C%20EN%20%7C%20JA%20%7C%20DE-764ba2?style=flat-square" alt="4 Languages" />
  <img src="https://img.shields.io/badge/Translate-Bing%20Free%20API-0078d4?style=flat-square" alt="Bing Free API" />
  <img src="https://img.shields.io/badge/License-MIT-green?style=flat-square" alt="MIT License" />
</p>

# OneMeetDown

**OneMeetDown** is a Manifest V3 browser extension for **Google Chrome** and **Microsoft Edge** that downloads Microsoft Teams & SharePoint meeting recordings and transcripts completely in-browser, with built-in **free Bing subtitle translation**, **multi-cloud support (International Global + 21Vianet China)**, **4-language i18n**, and **automatic Teams-only activation** for stronger security.

---

## Highlights & New Capabilities

### 1. Multi-Cloud Teams & SharePoint Support (Global + 21Vianet)
Works seamlessly across both worldwide commercial tenants and China sovereign tenants operated by 21Vianet (世纪互联):

| Cloud Environment | Supported Teams & SharePoint Domains | Media CDN & Stream API Support | Toolbar Badge |
| :--- | :--- | :--- | :---: |
| **International (Global)** | `teams.microsoft.com`, `teams.cloud.microsoft`, `teams.live.com`, `*.sharepoint.com`, `*.sharepoint.com.mcas.ms` | `*.svc.ms`, same-origin `oneDrive.transcode`, DASH-SEA AES-128-CBC | `GL` |
| **21Vianet (China / 世纪互联)** | `teams.microsoftonline.cn`, `*.teams.microsoftonline.cn`, `teams.microsoft.cn`, `*.sharepoint.cn`, `*.sharepoint.cn.mcas.ms` | `*.chinacloudapi.cn`, `*.officewebapps.cn`, `*.sovcloud.cn`, `*.svc.ms.cn`, `oneDrive.transcode` | `CN` |

### 2. Free Bing Subtitle Translation (No API Key Required)
Translate meeting transcripts with one click directly inside the extension:
- **Zero configuration**: Uses Microsoft Edge / Bing's free batch translation endpoint (`edge.microsoft.com/translate/translatetext`) with automatic fallback to Bing Web Translator (`ttranslatev3`).
- **Flexible output modes**:
  - **Bilingual (Original + Translation)**
  - **Bilingual (Translation + Original)**
  - **Translation only**
- **Works across all export formats**: Export translated/bilingual subtitles as **WebVTT (`.vtt`)**, **SRT (`.srt`)**, **Speaker-Grouped Text (`.txt`)**, **RAW JSON (`.json`)**, or embed them directly as a selectable **`tx3g` subtitle track inside the MP4 video**.
- **Smart caching & cancellation**: Re-switching formats or toggling bilingual order re-renders instantly from memory without redundant API calls.

<p align="center">
  <img src="docs/images/screenshot-transcript-translate.png" alt="Transcript Download and Bing Bilingual Translation Modal" width="96%" />
</p>

### 3. In-Browser Video Recording Downloader & Off-Thread MP4 Muxer
- Supports **Video + Audio (`.mp4`)**, **Audio Only (`.m4a`)**, and **Video Only (`.mp4`)**.
- Supports both legacy DASH `videomanifest` (`x-spopactoken` + DASH-SEA AES-128-CBC decryption) and modern `oneDrive.transcode` (Resource Timing session recovery + `cdnDecryptionKey` AES-128-CBC decryption).
- Runs fMP4-to-flat-MP4 muxing in a dedicated **Web Worker** (`mux-worker.js`) so the page stays responsive, with configurable concurrency (1–16) and automatic `Retry-After` backoff on HTTP 429 throttling.
- Accurately distinguishes client-decryptable DASH-SEA from hardware EME DRM (Widevine / PlayReady / FairPlay).

<p align="center">
  <img src="docs/images/screenshot-video-modal.png" alt="Video Recording Download Modal with Embedded Bilingual Subtitles" width="76%" />
</p>

### 4. Auto-Activation on Teams Pages Only (Security-First)
Unlike broad extensions that request `<all_urls>` or read cookies across the web, OneMeetDown follows strict least-privilege isolation:
- **Dormant on non-Teams websites**: Zero content scripts are injected on unrelated tabs; the toolbar icon stays clear and the popup explicitly shows **Dormant Mode**.
- **Automatic page recognition**: Automatically detects Teams & SharePoint video/recording pages (`/stream.aspx`, video `/embed.aspx`, Teams recap iframes) without cluttering regular SharePoint document libraries or Office web pages.
- **Live per-tab badge**: Automatically displays `GL` (Global) or `CN` (21Vianet) on active recording tabs (turning emerald green once media/transcript streams are captured).
- **Minimal permissions**: Only requests `storage` and strict Teams/SharePoint/Bing host allow-lists — **never** requests `cookies`, `tabs`, or `<all_urls>`.

### 5. Built-In 4-Language i18n (Chinese, English, Japanese, German)
Pre-translated with full key parity across:
- **Simplified Chinese** (`zh_CN`)
- **English** (`en`)
- **Japanese** (`ja`)
- **German** (`de`)

Follows your browser UI language automatically and supports **instant runtime language switching** from the extension popup.

<p align="center">
  <img src="docs/images/screenshot-popup-multilang.png" alt="Multi-Cloud Auto-Activation & Multi-Language Popup" width="96%" />
</p>

---

## Architecture Overview

```mermaid
flowchart LR
  A["Teams / SharePoint Page<br/>(Global .com & 21Vianet .cn)"] -->|"Whitelisted Match Only<br/>(Dormant elsewhere)"| B["intercept.js (MAIN World)<br/>Captures Manifest / Bearer / AES Key"]
  B -->|window.postMessage| C["content.js (Isolated World)<br/>Auto-Activate Gate & UI Modals"]
  C -->|"fMP4 Segments + Cues"| D["mux-worker.js (Web Worker)<br/>Flat MP4 + tx3g Subtitles"]
  C -->|"OMD_PAGE_STATUS<br/>(GL / CN Badge)"| E["background.js (MV3 Service Worker)"]
  C -->|"OMD_BING_TRANSLATE<br/>(Text Batches Only)"| E
  E -->|"Primary Batch API"| F["edge.microsoft.com/translate/translatetext"]
  E -.->|"Auto Fallback"| G["bing.com/ttranslatev3"]
```

---

## Installation (Chrome & Microsoft Edge)

1. Clone or download this repository:
   ```bash
   git clone https://github.com/ituff/OneMeetDown.git
   ```
2. Open your browser's Extensions page:
   - **Chrome**: `chrome://extensions`
   - **Microsoft Edge**: `edge://extensions`
3. Toggle on **Developer mode**.
4. Click **Load unpacked** and select the `src` folder inside this project.
5. Open any Teams / SharePoint / OneDrive meeting recording (International or 21Vianet). The extension automatically activates (`GL` / `CN` badge) and adds the **Download** menu above the video.

---

## Development, Testing & Packaging

```powershell
# Run automated test suite (Manifest, 4-locale parity, 21Vianet/Global logic, formatters, live Bing API)
node tests/run-tests.mjs

# Build release zip for Chrome Web Store / Edge Add-ons
pwsh scripts/package-extension.ps1
```

---

## Acknowledgments

Special thanks to **Brendan Gooden** and the original open-source project **[brendangooden/ms-teams-sharepoint-downloader](https://github.com/brendangooden/ms-teams-sharepoint-downloader)** for pioneering the in-browser SharePoint Stream DASH-SEA / `oneDrive.transcode` capture pipeline and off-main-thread flat MP4 muxer that inspired OneMeetDown.

---

## Author, WeChat Official Account & License

- **Author**: [ituff](https://github.com/ituff)
- **Repository**: [https://github.com/ituff/OneMeetDown](https://github.com/ituff/OneMeetDown)
- **License**: [MIT](LICENSE)

<p align="center">
  <img src="docs/images/wechat-qrcode.png" alt="WeChat Official Account QR Code" width="200" /><br/>
  <sub>Scan with WeChat to follow the author's official account (关注作者微信公众号)</sub>
</p>

<details>
  <summary>Preview: Built-in About Page (accessible via Popup → About tab or Extension Options)</summary>
  <p align="center">
    <img src="docs/images/screenshot-about.png" alt="OneMeetDown About Page" width="76%" />
  </p>
</details>
