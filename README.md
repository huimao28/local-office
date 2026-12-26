# LocalOffice

> **100% 本地离线运行的开源 Web Office 全家桶（Word / Excel / PowerPoint / PDF）**
> 高度贴合 **Microsoft Office** 功能与 Ribbon 布局，融合 **Material 3 Expressive** 现代动态视觉，专为 **Googlebook、Chromebook 及全平台 Chromium 桌面浏览器** 打造。

## 核心特性

- **零后端文档处理 · 绝对隐私**：基于 **ONLYOFFICE Web SDK (`web-apps` + `sdkjs`)** 与 **`cryptpad/onlyoffice-x2t-wasm`**，所有文件解析、编辑、公式计算与格式转换 100% 在浏览器本机完成；自建服务器仅做纯静态文件分发。
- **Microsoft Office × Material 3 Expressive**：
  - 外层多文档工作台（启动中心 Home Hub、融合标题栏、M3 Split Button、FAB Menu、Backstage 文件面板）基于 `@material/material-color-utilities` 随 **Word 蓝 / Excel 绿 / PPT 暖橙** 动态生成明暗 Tonal 色板；
  - 内层保留 Microsoft Office 完整 Ribbon 骨架，并通过自定义 Theme JSON + 同源 CSS Skin 注入升级为胶囊激活态与柔和圆角层次。
- **全平台 Chromium 离线 PWA**：
  - **File System Access API**：`Ctrl+S` 原地覆写保存至本机磁盘（Firefox / Safari 自动降级为导出下载）；
  - **PWA `file_handlers` + `launchQueue`**：在 Googlebook / ChromeOS / Windows / macOS 文件管理器中双击 `.docx / .xlsx / .pptx / .csv / .pdf` 直接唤起；
  - **OPFS + IndexedDB + Service Worker**：彻底断网照常启动、本机草稿崩溃恢复；
  - **Local Font Access API + 度量兼容字体映射**：减少跨平台文档分页漂移。

## 一键部署到你自己的服务器（推荐）

### 方式 A：腾讯云国内服务器 GitHub Actions 自动部署（零拉取超时，最省心）

如果你的服务器在国内节点，直接拉取 Docker Hub / GitHub 容易超时。本仓库已内置 [deploy-tencent-cloud.yml](.github/workflows/deploy-tencent-cloud.yml)，可在 GitHub 海外 Runner 自动完成 ONLYOFFICE 9.3 + `x2t-wasm` + 前端 PWA 构建，并增量 `rsync` 到你的腾讯云服务器自动配置 Nginx：

👉 查看 3 步配置指南：[deploy/TENCENT_CLOUD_DEPLOY.md](deploy/TENCENT_CLOUD_DEPLOY.md)

### 方式 B：服务器本机 Docker Compose 一键构建

只需一台带 Docker 的轻量服务器（1核1G VPS 即可，无后端文档计算负载）：

```bash
git clone https://github.com/huimao28/local-office.git
cd local-office
docker compose up -d --build
```

Docker 多阶段构建会自动完成：
1. 从 `onlyoffice/documentserver:9.3.1` 提取纯静态前端资产并生成字体清单；
2. 注入 `onlyoffice-skin/themes/theme-m3-light.json` 与 `theme-m3-dark.json`；
3. 拉取 `cryptpad/onlyoffice-x2t-wasm` (`v9.3.2+4`) 并预压缩 `.gz`；
4. 构建本项目的 React + M3 Expressive PWA 静态产物；
5. 输出仅包含静态资源的精简 Nginx 容器（监听 `8080` 端口）。

> **启用 HTTPS（PWA 与本地文件 API 必需）**：建议在宿主机前端挂一层 [deploy/Caddyfile](deploy/Caddyfile)（自动签发 Let's Encrypt 证书）或 Nginx HTTPS 反向代理指向 `127.0.0.1:8080`。

## 本地开发

```bash
pnpm install

# 1) 轻量前端开发模式（秒启，内置 M3 Expressive 交互预览画布）
pnpm dev

# 2) 拉取完整 ONLYOFFICE 9.3 + x2t-wasm 静态运行时到本地 public/vendor/（需安装 Docker）
pnpm fetch:assets
pnpm dev
```

## 致谢与参考

- [ONLYOFFICE/web-apps](https://github.com/ONLYOFFICE/web-apps) & [ONLYOFFICE/sdkjs](https://github.com/ONLYOFFICE/sdkjs)
- [cryptpad/onlyoffice-x2t-wasm](https://github.com/cryptpad/onlyoffice-x2t-wasm)
- [baotlake/office-website](https://github.com/baotlake/office-website) & [agentbridges-ai/onlyoffice-browser](https://github.com/agentbridges-ai/onlyoffice-browser)

## 开源协议

本项目采用 **GNU Affero General Public License v3.0 (AGPL-3.0)** 开源，详见 [LICENSE](LICENSE)。
