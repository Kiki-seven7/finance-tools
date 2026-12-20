# finance-tools · Kiki 的工具箱

把 5 个财务 Skill 收进一个可自托管的网页工作台：选功能入口 → 上传原始文件 → 自动调用对应 Skill 运算 → 看指标与明细预览 → 导出结果 → 随时回看历史运算。

- **自托管**：一条 `docker compose up -d --build` 跑在自己的服务器 / NAS / 内网上；5 个 Skill 已随仓库打包（`workbench/vendor/skills/`），**不依赖 WorkBuddy 桌面端**，数据只落在你自己的数据卷里。
- **也可本机跑**：macOS 上照旧用 WorkBuddy 的编辑器引擎与 PDF 引擎（更快），没有时自动回退到内置的 openpyxl / PyMuPDF / Tesseract。

> 🌐 **在线展示页**：<https://kiki-seven7.github.io/finance-tools/>
> 展示页由 GitHub Pages 托管在 `docs/`，只做项目介绍与界面预览。GitHub Pages 只能托管静态文件、不能运行 Python，所以**真正的上传 / 运算 / 导出需要一个自托管的后端**（见下文「部署与运行」：Docker 一条命令即可）。

---

## 功能入口

| 入口 | 对应 Skill | 输入 | 输出 |
| --- | --- | --- | --- |
| 收入成本计提 | `accrual-income-cost` | `.xlsx` / `.xlsm`（收入成本数据） | 计提工作簿 |
| 流水凭证导入 | `liushui-voucher-import-kiki` | `.xlsx` / `.xlsm` / `.csv`（银行流水） | 凭证模板 |
| 金蝶日记账导入 | `kingdee-journal-import` | `.xlsx` / `.xlsm` / `.csv`（银行流水） | 按账户拆分的金蝶日记账导入工作簿 |
| HK往来生成 | `hk-dealings` | `.xlsx` / `.xlsm` | 各主体往来工作簿 |
| 越南发票提取 | `vn-invoice-extract` | 付款流水文件夹或 `.zip`（内含 PDF） | `越南发票抓取结果.xlsx`（汇总 / 明细） |

### 工作台能力

- **登录保护**：多账号注册 / 登录、用户名与密码修改；PBKDF2 哈希 + 随机盐；HttpOnly 会话 Cookie（12 小时）+ 跨源模式下的 Bearer 令牌，连续失败限流。
- **上传与拖拽**：单文件、拖拽；目录型入口支持选择文件夹或 `.zip`（安全解压，拒绝路径穿越）。
- **结果仪表盘**：核心指标卡（金额千位分隔）、备注提示；多工作簿可切换、多选导出（zip）。
- **明细预览**：表格预览产物工作表，单元格换行保留，超长内容省略可悬停。
- **历史回看**：每次运行（成功 / 失败）都会在数据目录 `runs/<run_id>/` 留快照，「最近运行」可随时点开查看指标、明细预览并重新导出。
- **技能包管理**：技能汇总页可预览 Skill 文件（`SKILL.md`、脚本、参考规则）并下载整包 zip。
- **其他细节**：顶栏月历（2025–2027 节假日 / 调休标记）、上传前文件校验、可替换头像、双视图切换。

---

## 部署与运行

工作台是「单页前端 + Python 调度后端」的单进程服务。5 个 Skill 的桌面依赖已全部有跨平台实现，容器 / Linux 上 5 个入口都能正常跑完：

| 原先的桌面依赖 | 自托管后的实现 |
| --- | --- |
| `editor_sdk`（WorkBuddy 编辑器引擎）生成 xlsx | openpyxl：`workbench/vendor/skills/*/scripts/build_xlsx.py` + `xlsx_build.py` 自动选择 |
| `workbuddy-pdf` 引擎提取越南发票文本 | PyMuPDF（按坐标重组文本行），扫描件回退 Tesseract OCR（`vie+eng`） |
| macOS PDFKit / Vision 回退 | 仅 macOS 才用；Linux / 容器里走 PyMuPDF → Tesseract |

### 方式一：Docker Compose 自托管（推荐）

前置：一台能跑 Docker 的机器（Linux 服务器 / NAS / 有 Docker 的 macOS 或 Windows）。镜像内置 Node.js（技能里的 spec 生成）与 Tesseract（越南语 + 英语 OCR），Python 依赖 `openpyxl`、`pymupdf` 随镜像安装。

```bash
git clone https://github.com/Kiki-seven7/finance-tools.git
cd finance-tools
docker compose up -d --build
```

- 打开 `http://<服务器IP>:8765`，默认账号 **`kiki` / `kiki2026`**（首次启动自动创建）。**登录后请立即点右上角账号 →「修改」改掉用户名与密码**，或 `docker exec -it kiki-workbench python tools/set_login.py 新用户名 新密码`（改完旧会话全部失效）。
- 数据都在命名卷 `kiki_data`（容器内 `/data`）：`runs/` 历史运算与产物、`auth.json` 账号、`sessions.json` 会话、`assets/` 头像、`skill_manifest.json` 清单。`docker compose down` 不删数据，`docker compose down -v` 才会清空。
- 想落到宿主机目录方便备份（NAS 常见）：把 `docker-compose.yml` 里 `- ./kiki-data:/data` 取消注释，并注释掉 `- kiki_data:/data`（及文件末尾的 `volumes:` 段）。
- 国内网络构建慢：把 `docker-compose.yml` 里 `build.args` 两行取消注释（切换清华 APT / pip 镜像）后再 `docker compose up -d --build`；或直接 `docker build -t kiki-workbench --build-arg APT_MIRROR=mirrors.tuna.tsinghua.edu.cn --build-arg PIP_INDEX_URL=https://pypi.tuna.tsinghua.edu.cn/simple .`。
- 不用 Compose 也可以：

  ```bash
  docker build -t kiki-workbench .
  docker run -d --name kiki-workbench --restart unless-stopped \
    -p 8765:8765 -v kiki_data:/data kiki-workbench
  ```

- 查看日志 / 健康状态：`docker compose logs -f --tail 100`、`docker inspect --format '{{.State.Health.Status}}' kiki-workbench`。
- 更新版本：`git pull && docker compose up -d --build`（数据卷保留）。

镜像里做了什么：`FROM python:3.12-slim` → `apt-get install nodejs tesseract-ocr tesseract-ocr-vie tesseract-ocr-eng` → `pip install -r requirements.txt` → 拷贝 `tools/`、`workbench/`（含 `vendor/skills/`）→ 以 `KIKI_HOME=/data`、`KIKI_HOST=0.0.0.0`、`KIKI_PORT=8765` 启动 `python workbench/server.py`。

### 方式二：不用 Docker（裸机 Linux / macOS）

依赖：Python 3.10+（`pip install -r requirements.txt`：openpyxl、pymupdf）、Node.js 18+（HK 往来、越南发票的 spec 生成）；扫描件 OCR 需要系统装 Tesseract 及越南语语言包（Debian / Ubuntu：`apt install tesseract-ocr tesseract-ocr-vie tesseract-ocr-eng`；macOS：`brew install tesseract tesseract-lang`）。

```bash
git clone https://github.com/Kiki-seven7/finance-tools.git
cd finance-tools
pip install -r requirements.txt
python3 tools/check_skills.py                 # 预检：5 个入口应全部 [OK]
KIKI_HOME=~/kiki-data KIKI_HOST=127.0.0.1 KIKI_PORT=8765 python3 workbench/server.py
```

systemd 常驻示例见 `deploy/kiki-workbench.service.example`。

### 方式三：本机运行（macOS + WorkBuddy 桌面端）

保留原有用法，优先用桌面端能力（更快）：5 个 Skill 优先取 `~/.workbuddy/skills/`，xlsx 构建优先用 WorkBuddy 的 `editor_sdk`，越南发票优先用 `workbuddy-pdf` 引擎 + macOS PDFKit / Vision OCR。

```bash
python3 tools/check_skills.py
WORKBENCH_PORT=8765 python3 workbench/server.py   # 或 ./workbench/start.sh
open http://127.0.0.1:8765
```

不启动 WorkBuddy 时也会自动回退到仓库内打包的 Skill + openpyxl / PyMuPDF，结果与容器内一致。首次启动默认账号同样是 **`kiki` / `kiki2026`**；改密：页面右上角「修改」或 `python3 tools/set_login.py`。本机运行时产物写入 `workbench/runs/<run_id>/out/`（已被 `.gitignore` 忽略，不会入库）。

### 环境变量

| 变量 | 默认值 | 说明 |
| --- | --- | --- |
| `KIKI_HOME` | `workbench/` | 数据目录：`runs/`、`auth.json`、`sessions.json`、`assets/`、`skill_manifest.json`；容器内为 `/data` |
| `KIKI_HOST` | `127.0.0.1` | 监听地址；容器内 `0.0.0.0` |
| `KIKI_PORT` | `8765` | 监听端口（兼容旧名 `WORKBENCH_PORT`） |
| `KIKI_SKILLS_DIR` | 自动 | 指定 Skill 根目录；优先级 `KIKI_SKILLS_DIR` > `workbench/vendor/skills` > `~/.workbuddy/skills` |
| `KIKI_ALLOW_ORIGINS` | 空 | 允许跨源访问后端的前端来源（逗号分隔，或 `*`）。只有前端与后端不同源时才需要，例如 `https://kiki-seven7.github.io` |
| `KIKI_XLSX_BUILDER` | `auto` | `auto`（有 editor_sdk 用它，否则 openpyxl）/ `editor_sdk` / `openpyxl` |
| `KIKI_NODE` | `node` | 指定 Node.js 可执行文件 |
| `KIKI_TESSERACT` | `tesseract` | 指定 Tesseract 可执行文件 |
| `VN_SKIP_PDF_ENGINE` | 空 | 置 `1` 跳过 `workbuddy-pdf` 引擎，强制走 PyMuPDF / Tesseract |

### 反向代理 / HTTPS 与 GitHub Pages

- **公网访问建议走 HTTPS 反向代理**：后端保持 `KIKI_HOST=127.0.0.1`（compose 端口改为 `"127.0.0.1:8765:8765"`），用 Nginx 或 Caddy 终止 TLS 后转发到 `127.0.0.1:8765`——同源访问，不需要配置 CORS。示例见 `deploy/nginx.conf.example`、`deploy/Caddyfile.example`（记得把 `client_max_body_size` 调到 400MB 级别：上传走 base64 JSON，300MB 原始文件约 400MB 请求体）。
- **只在内网 / NAS 用**：直接 `http://<内网IP>:8765` 即可，或把端口映射到局域网，不暴露公网。
- **前端跨源连接后端（可选）**：`workbench/web/index.html` 也支持部署到静态托管（如 Pages）后连接远端后端：用 `?api=https://tools.example.com` 指定后端地址（记入 `localStorage.kiki_api_base`），登录后前端用 `Authorization: Bearer <token>` 调用接口、导出走 blob 下载。此时后端需设置 `KIKI_ALLOW_ORIGINS=https://kiki-seven7.github.io`（或 `*`）。同源部署（直接访问后端地址）不需要这些。
- 公网暴露前务必：改掉默认账号密码、启用 HTTPS、按需限制来源 IP。

---

## 目录结构

```
finance-tools/
├── README.md
├── Dockerfile                 # 自托管镜像（python:3.12-slim + Node.js + Tesseract）
├── docker-compose.yml         # 一键构建 / 启动 / 数据卷
├── requirements.txt           # openpyxl、pymupdf
├── .dockerignore
├── deploy/                    # 部署示例：Nginx / Caddy 反代、systemd 单元
├── docs/                      # GitHub Pages 静态展示页（docs/index.html）
├── tools/
│   ├── check_skills.py        # 技能清单与依赖预检（KIKI_HOME/KIKI_SKILLS_DIR 感知）
│   ├── set_login.py           # 命令行管理登录账号
│   └── csv_to_xlsx.py         # CSV 编码/分隔符识别转 xlsx
└── workbench/
    ├── server.py              # 调度后端（/api/*、登录保护、CORS、静态页面）
    ├── auth.py                # 多账号鉴权与会话
    ├── start.sh               # 本机一键预检并启动
    ├── web/
    │   ├── index.html         # 单页前端（技能汇总 / 演算中心 / 最近运行）
    │   └── assets/logo.jpg
    ├── vendor/skills/         # 随仓库打包的 5 个 Skill（含跨平台 xlsx 构建 / 文本提取）
    └── tests/                 # 冒烟测试与样例文件
```

### 接口概览

| 方法 | 路径 | 说明 |
| --- | --- | --- |
| GET | `/api/auth/status` | 当前登录状态 |
| POST | `/api/auth/login` · `/register` · `/logout` · `/change` | 登录、注册、退出、改密 / 改名（登录 / 注册响应含 `token`） |
| GET | `/api/skills` | 技能校验结果、最近运行、头像 |
| POST | `/api/run` | 上传并执行 Skill（单文件或目录型） |
| GET | `/api/run-detail?run=` | 回看某次历史运行 |
| GET | `/api/download?run=&f=` | 下载产物（多个 `f` 打包 zip） |
| GET | `/api/skill-files?skill_id=` · `/api/skill-package?skill_id=` | 预览 / 下载技能包 |
| GET / POST | `/api/avatar` | 读取 / 更换头像 |

鉴权：同源用 `kiki_session` HttpOnly Cookie；跨源或脚本调用用 `Authorization: Bearer <token>`。配置了 `KIKI_ALLOW_ORIGINS` 时，服务会响应 CORS 预检（`OPTIONS`）、回显来源并暴露 `Content-Disposition`。

---

## 数据与隐私

- 所有上传、计算、生成都在你自己的机器上完成：自托管时服务跑在你的服务器 / NAS 容器里，数据落在 `KIKI_HOME`（容器内 `/data` 数据卷）；本机运行时只监听 `127.0.0.1`。
- 仓库不包含任何真实业务数据：`workbench/runs/`、`auth.json`、`sessions.json`、`skill_manifest.json` 均被忽略；`tests/samples/` 与 `vendor/skills/*/tests` 为合成样例。
- AI 输出结果仅作效率辅助，入账前请按财务制度人工复核。
