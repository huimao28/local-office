# 腾讯云国内服务器一键自动化部署指南（GitHub Actions）

本部署方案专门针对**腾讯云国内节点（广州 / 上海 / 北京等）**设计：

- **所有境外重型构建全部在 GitHub Actions 海外 Runner 完成**：自动拉取 `onlyoffice/documentserver:9.3.1` 静态包 + `cryptpad/onlyoffice-x2t-wasm` + 构建前端 PWA，**你的腾讯云服务器无需拉取 Docker Hub 或 GitHub**，彻底规避国内网络超时。
- **自动增量部署**：首次部署自动同步完整静态运行时并利用腾讯云内网镜像自动安装配置 Nginx；此后每次 `git push` 只通过 `rsync` 增量同步约 300 KB 的前端更新，约 30 秒完成上线。

---

## 第一步：在 GitHub 仓库配置 Secrets（2 分钟）

打开你的仓库设置页：
`https://github.com/huimao28/local-office/settings/secrets/actions`

点击 **New repository secret**，添加以下变量：

| Secret 名称 | 是否必填 | 填写说明 |
| :--- | :---: | :--- |
| `SSH_HOST` | **必填** | 你的腾讯云服务器公网 IP（例如 `123.45.67.89`） |
| `SSH_USER` | 选填 | 登录用户名（默认 `root`，轻量应用服务器一般填 `root` 或 `ubuntu` / `lighthouse`） |
| `SSH_PORT` | 选填 | SSH 端口（默认 `22`） |
| `SSH_PRIVATE_KEY` | 二选一（推荐） | SSH 私钥完整内容（`-----BEGIN ...-----` 到 `-----END ...-----`） |
| `SSH_PASSWORD` | 二选一 | 如果你用密码登录，直接填 SSH 登录密码即可（无需同时填私钥） |
| `DEPLOY_DOMAIN` | 推荐填 | 绑定的二级域名（例如 `office.huimaotech.com`）；填写后会自动配置独立 Nginx vhost（不影响同机其他站点）并自动通过 Certbot 申请免费 HTTPS 证书 |
| `DEPLOY_PORT` | 选填 | 仅在未填 `DEPLOY_DOMAIN` 时生效，默认 `8080` |

---

## 第二步：腾讯云控制台放行端口

1. 登录 **腾讯云控制台**（轻量应用服务器 Lighthouse 或云服务器 CVM）。
2. 进入你的实例 → **防火墙 / 安全组** → 添加入站规则：
   - 协议：`TCP`
   - 端口：`8080`（如果你在 `DEPLOY_PORT` 改成了其他端口，就放行对应端口）
   - 来源：`0.0.0.0/0`

---

## 第三步：一键触发部署

1. 打开 `https://github.com/huimao28/local-office/actions`。
2. 在左侧选择 **Deploy to Tencent Cloud** → 点击右上角 **Run workflow** → 点击绿色按钮运行。
3. 首次运行约 3～5 分钟（需要同步 ONLYOFFICE 9.3 + `x2t-wasm` 静态资产）；看到绿色勾后，直接浏览器访问：
   `http://<你的腾讯云IP>:8080`

> 以后只要 `git push` 到 `main` 分支就会自动触发增量更新（约 30 秒），不会重复同步 ONLYOFFICE 大包。

---

## 第四步：暂无域名时如何测试 PWA 与 `Ctrl+S` 原地保存？

Chrome / Googlebook / Chromebook 要求 PWA 安装与 `File System Access API` 在 HTTPS 下才启用。在你**还没绑定域名的测试阶段**，可以在浏览器里临时加一条白名单：

1. 在 Chrome / Googlebook / Edge 地址栏打开：`chrome://flags/#unsafely-treat-insecure-origin-as-secure`
2. 设为 **Enabled**，在输入框填入你的测试地址：`http://<你的腾讯云IP>:8080`
3. 重启浏览器后重新访问，即可**无域名直接体验完整 PWA 安装、断网离线启动与 `Ctrl+S` 原地保存**！

### 后续正式绑定域名开启 HTTPS（以 `huimaodocs.com` 为例）
1. 在腾讯云 **DNSPod** 添加 `@` 和 `www` 的 `A` 记录指向你的腾讯云公网 IP；
2. 在 GitHub 仓库 **Settings → Secrets and variables → Actions**：
   - **Secrets** 中新增 `DEPLOY_DOMAIN` = `huimaodocs.com`；
   - **Variables** 中新增 `VITE_ICP_RECORD` = 你的备案号（如 `粤ICP备2026xxxxxx号-1`），网站主页底部会自动展示合规的工信部备案链接；
3. 前往 GitHub Actions 点一次 **Run workflow**，脚本会自动配置独立 Nginx vhost 并尝试通过 Certbot 签发免费 HTTPS 证书。
