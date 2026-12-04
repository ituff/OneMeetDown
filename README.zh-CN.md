<p align="center">
  <img src="docs/images/hero-banner.png" alt="OneMeetDown 横幅" width="100%" />
</p>

<p align="center">
  <a href="README.md">English</a> | <strong>简体中文</strong>
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Manifest-V3-5b67e0?style=flat-square" alt="Manifest V3" />
  <img src="https://img.shields.io/badge/浏览器-Chrome%20%7C%20Edge-0078d4?style=flat-square" alt="Chrome & Edge" />
  <img src="https://img.shields.io/badge/Teams%20多云-国际版%20%2B%20世纪互联-10b981?style=flat-square" alt="国际版与世纪互联" />
  <img src="https://img.shields.io/badge/多语言-中%20%7C%20英%20%7C%20日%20%7C%20德-764ba2?style=flat-square" alt="四国语言" />
  <img src="https://img.shields.io/badge/字幕翻译-Bing%20免费接口-0078d4?style=flat-square" alt="Bing 免费翻译" />
  <img src="https://img.shields.io/badge/License-MIT-green?style=flat-square" alt="MIT License" />
</p>

# OneMeetDown

**OneMeetDown** 是一款适用于 **Google Chrome** 和 **Microsoft Edge**（Manifest V3）的浏览器扩展，可在浏览器内直接下载 Microsoft Teams / SharePoint 会议录像与转录字幕，内置 **Bing 免费字幕翻译**、**多云 Teams（国际版 + 世纪互联版）支持**、**中英日德四国语言界面**，以及**仅识别 Teams 页面自动启用**的安全隔离机制。

---

## 核心特性与新增能力

### 1. 多云 Teams / SharePoint 原生支持（国际版 + 世纪互联）
同时完整兼容国际版 Microsoft 365 与中国大陆世纪互联（21Vianet）运营的 Teams / SharePoint 环境：

| 云环境 | 支持的 Teams 与 SharePoint 域名 | 媒体流与 CDN 适配 | 工具栏徽章 |
| :--- | :--- | :--- | :---: |
| **国际版 (Global)** | `teams.microsoft.com`、`teams.cloud.microsoft`、`teams.live.com`、`*.sharepoint.com`、`*.sharepoint.com.mcas.ms` | `*.svc.ms`、同源 `oneDrive.transcode`、DASH-SEA AES-128-CBC | `GL` |
| **世纪互联版 (21Vianet)** | `teams.microsoftonline.cn`、`*.teams.microsoftonline.cn`、`teams.microsoft.cn`、`*.sharepoint.cn`、`*.sharepoint.cn.mcas.ms` | `*.chinacloudapi.cn`、`*.officewebapps.cn`、`*.sovcloud.cn`、`*.svc.ms.cn`、`oneDrive.transcode` | `CN` |

### 2. 内置 Bing 免费字幕翻译（无需 API Key）
无需申请任何密钥，在弹窗内一键完成会议字幕翻译：
- **双通道免费引擎**：默认调用 Microsoft Edge / Bing 免费批量翻译接口（`edge.microsoft.com/translate/translatetext`），异常时自动回退至 Bing 网页翻译（`ttranslatev3`）。
- **三种输出模式**：
  - **双语（原文在上，译文在下）**
  - **双语（译文在上，原文在下）**
  - **仅译文**
- **全格式支持**：翻译结果可直接导出为 **WebVTT (`.vtt`)**、**SRT (`.srt`)**、**按发言人分组文本 (`.txt`)**、**原始 JSON (`.json`)**，也支持直接作为 **`tx3g` 软字幕轨道内嵌到下载的 MP4 视频中**。
- **内存缓存与进度控制**：翻译结果按语种自动缓存，切换导出格式或双语顺序时实时刷新预览，无需重复请求；支持随时取消翻译任务。

<p align="center">
  <img src="docs/images/screenshot-transcript-translate.png" alt="转录字幕下载与 Bing 双语翻译界面" width="96%" />
</p>

### 3. 纯浏览器端会议录像下载与后台混流
- 支持 **视频 + 音频 (`.mp4`)**、**仅音频 (`.m4a`)**、**仅视频 (`.mp4`)** 三种下载模式。
- 同时支持传统 DASH `videomanifest`（含 `x-spopactoken` 与 DASH-SEA AES-128-CBC 解密）与新版 `oneDrive.transcode`（Resource Timing 会话捕获 + `cdnDecryptionKey` AES-128-CBC 解密）。
- 使用独立 **Web Worker**（`mux-worker.js`）将 fMP4 混流为标准可拖动 MP4，不卡顿页面；支持 1–16 路并发下载及 HTTP 429 自动退避重试。
- 精准区分可解密的 DASH-SEA 与硬件级 EME DRM（Widevine / PlayReady / FairPlay）。

<p align="center">
  <img src="docs/images/screenshot-video-modal.png" alt="会议录像下载与内嵌双语字幕界面" width="76%" />
</p>

### 4. 自动识别 Teams 页面启用（更安全的最小权限设计）
OneMeetDown 采用严格的白名单隔离策略，兼顾易用性与企业级隐私安全：
- **非 Teams 网站自动休眠**：不申请 `<all_urls>` 权限，在普通网页上零脚本注入、零性能开销，弹窗明确提示“插件保持休眠（更安全）”。
- **智能识别录像播放页**：精准识别 `/stream.aspx`、视频 `/embed.aspx` 及 Teams 会议回放 iframe，不会误注入到 SharePoint 文档库或 Word/Excel/PPT 网页。
- **标签页实时状态徽章**：识别到录像页后自动在工具栏显示 `CN`（世纪互联）或 `GL`（国际版）徽章，捕获到视频流或字幕后转为绿色就绪状态。
- **最小权限原则**：仅声明 `storage` 与明确的 Teams / SharePoint / Bing 域名权限，**绝不申请** `cookies`、`tabs` 或全站权限。

### 5. 预置中 / 英 / 日 / 德四国语言（支持实时切换）
完整本地化扩展名称、按钮、模态框、进度提示与错误说明：
- **简体中文** (`zh_CN`)
- **英语** (`en`)
- **日语** (`ja`)
- **德语** (`de`)

默认自动跟随浏览器语言，也可在扩展弹窗内**随时切换界面语言**与**默认目标翻译语言**并即时生效。

<p align="center">
  <img src="docs/images/screenshot-popup-multilang.png" alt="多云自动激活与多语言弹窗展示" width="96%" />
</p>

---

## 工作架构

```mermaid
flowchart LR
  A["Teams / SharePoint 页面<br/>（国际版 .com 与 世纪互联 .cn）"] -->|"仅白名单域名注入<br/>（其余站点零注入休眠）"| B["intercept.js (MAIN World)<br/>捕获 Manifest / Bearer / AES 密钥"]
  B -->|window.postMessage| C["content.js (Isolated World)<br/>页面自动识别门控与下载弹窗"]
  C -->|"fMP4 分片 + 字幕轨"| D["mux-worker.js (Web Worker)<br/>后台封装 MP4 + tx3g 字幕"]
  C -->|"OMD_PAGE_STATUS<br/>（GL / CN 标签页徽章）"| E["background.js (MV3 Service Worker)"]
  C -->|"OMD_BING_TRANSLATE<br/>（仅发送字幕文本）"| E
  E -->|"主批量翻译接口"| F["edge.microsoft.com/translate/translatetext"]
  E -.->|"自动容灾回退"| G["bing.com/ttranslatev3"]
```

---

## 安装方式（Chrome 与 Microsoft Edge）

1. 克隆或下载本项目：
   ```bash
   git clone https://github.com/ituff/OneMeetDown.git
   ```
2. 打开浏览器扩展程序管理页面：
   - **Chrome**：`chrome://extensions`
   - **Microsoft Edge**：`edge://extensions`
3. 打开右上角 **开发者模式**。
4. 点击 **加载已解压的扩展程序**，选择项目中的 `src` 目录。
5. 打开任意国际版或世纪互联版 Teams / SharePoint / OneDrive 会议录像页面，插件会自动激活（工具栏显示 `GL` 或 `CN` 徽章），点击视频上方的 **下载** 按钮即可使用。

---

## 测试与打包

```powershell
# 运行自动化测试（Manifest、四国语言一致性、国际版/世纪互联逻辑、字幕格式转换、Bing 免费接口实测）
node tests/run-tests.mjs

# 构建可上传至 Chrome / Edge 应用商店的发布压缩包
pwsh scripts/package-extension.ps1
```

---

## 致谢

衷心感谢 **Brendan Gooden** 及开源项目 **[brendangooden/ms-teams-sharepoint-downloader](https://github.com/brendangooden/ms-teams-sharepoint-downloader)**。本项目的浏览器端 SharePoint Stream DASH-SEA / `oneDrive.transcode` 捕获机制与 Web Worker MP4 混流思路均深受其启发，在此基础上扩展了多云（国际版 + 世纪互联）、Bing 免费字幕翻译、四国语言 i18n 与自动识别激活安全机制。

---

## 作者、微信公众号与开源协议

- **作者**：[ituff](https://github.com/ituff)
- **项目地址**：[https://github.com/ituff/OneMeetDown](https://github.com/ituff/OneMeetDown)
- **开源协议**：[MIT](LICENSE)

<p align="center">
  <img src="docs/images/wechat-qrcode.png" alt="作者微信公众号二维码" width="200" /><br/>
  <sub>微信扫一扫关注作者公众号，获取最新更新与技术分享</sub>
</p>

<details>
  <summary>预览：插件内置「关于」页面（可通过扩展弹窗「关于」标签页或扩展选项打开）</summary>
  <p align="center">
    <img src="docs/images/screenshot-about.png" alt="OneMeetDown 关于页面" width="76%" />
  </p>
</details>
