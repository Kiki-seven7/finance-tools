# finance-tools · Kiki 的工具箱

把 5 个财务 Skill 收进一个**纯本机运行**的网页工作台：选功能入口 → 上传原始文件 → 自动调用对应 Skill 运算 → 看指标与明细预览 → 导出结果 → 随时回看历史运算。

> 🌐 **在线展示页**：<https://kiki-seven7.github.io/finance-tools/>
> 展示页由 GitHub Pages 托管在 `docs/`，只做项目介绍与界面预览；**真正的上传 / 运算 / 导出依赖本机后端**（见下文「本地运行」）。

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

- **登录保护**：多账号注册 / 登录、用户名与密码修改；PBKDF2 哈希 + 随机盐；HttpOnly 会话 Cookie（12 小时），连续失败限流。
- **上传与拖拽**：单文件、拖拽；目录型入口支持选择文件夹或 `.zip`（安全解压，拒绝路径穿越）。
- **结果仪表盘**：核心指标卡（金额千位分隔）、备注提示；多工作簿可切换、多选导出（zip）。
- **明细预览**：表格预览产物工作表，单元格换行保留，超长内容省略可悬停。
- **历史回看**：每次运行（成功 / 失败）都会在 `runs/<run_id>/` 留快照，「最近运行」可随时点开查看指标、明细预览并重新导出。
- **技能包管理**：技能汇总页可预览 Skill 文件（`SKILL.md`、脚本、参考规则）并下载整包 zip。
- **其他细节**：顶栏月历（2025–2027 节假日 / 调休标记）、上传前文件校验、可替换头像、双视图切换。

---

## 本地运行

### 前置条件

- **macOS**（越南发票提取的回退文本提取 / OCR 依赖系统 PDFKit、Vision，通过 `osascript` 调用）
- **Python 3.10+**（实测 3.13）与 `openpyxl`
- **Node.js 20+**（HK 往来、越南发票的工作簿生成）
- **WorkBuddy 桌面端**：提供 `~/.workbuddy/skills/` 下的 5 个 Skill，以及本机 `editor_sdk` 与 `workbuddy-pdf` 引擎

确认 5 个 Skill 已位于 `~/.workbuddy/skills/`：

```
accrual-income-cost  liushui-voucher-import-kiki  kingdee-journal-import  hk-dealings  vn-invoice-extract
```

### 启动

```bash
git clone https://github.com/Kiki-seven7/finance-tools.git
cd finance-tools

# 1. 预检 5 个 Skill 与本机依赖（会生成 workbench/skill_manifest.json）
python3 tools/check_skills.py

# 2. 启动本地工作台（仅监听 127.0.0.1）
WORKBENCH_PORT=8765 python3 workbench/server.py

# 3. 浏览器打开
open http://127.0.0.1:8765
```

也可以直接运行 `./workbench/start.sh`（默认使用 WorkBuddy 内置 Python，必要时修改脚本里的 `PY`）。

- 首次启动且 `workbench/auth.json` 不存在时，会自动创建默认账号 **`kiki` / `kiki2026`**。登录后请立即点右上角账号 →「修改」，或运行 `python3 tools/set_login.py` 修改；也可以在登录页「注册新账号」。
- 运行产物写入 `workbench/runs/<run_id>/out/`；该目录、登录文件与生成清单已加入 `.gitignore`，不会进入 Git。

### 测试

```bash
# 冒烟测试（需本地服务已启动）
python3 workbench/tests/smoke_test.py
```

---

## 目录结构

```
finance-tools/
├── README.md
├── .gitignore                 # 排除 runs / auth / sessions / manifest / 个人资料
├── docs/                      # GitHub Pages 静态展示页（docs/index.html）
├── tools/
│   ├── check_skills.py        # 技能清单与依赖预检
│   ├── set_login.py           # 命令行管理登录账号
│   └── csv_to_xlsx.py         # CSV 编码/分隔符识别转 xlsx
└── workbench/
    ├── server.py              # 本地调度层（127.0.0.1:8765，/api/*，登录保护）
    ├── auth.py                # 多账号鉴权与会话
    ├── start.sh               # 一键预检并启动
    ├── web/
    │   ├── index.html         # 单页前端（技能汇总 / 演算中心 / 最近运行）
    │   └── assets/logo.jpg
    └── tests/                 # 冒烟测试与样例文件
```

### 接口概览

| 方法 | 路径 | 说明 |
| --- | --- | --- |
| GET | `/api/auth/status` | 当前登录状态 |
| POST | `/api/auth/login` · `/register` · `/logout` · `/change` | 登录、注册、退出、改密 / 改名 |
| GET | `/api/skills` | 技能校验结果、最近运行、头像 |
| POST | `/api/run` | 上传并执行 Skill（单文件或目录型） |
| GET | `/api/run-detail?run=` | 回看某次历史运行 |
| GET | `/api/download?run=&f=` | 下载产物（多个 `f` 打包 zip） |
| GET | `/api/skill-files?skill_id=` · `/api/skill-package?skill_id=` | 预览 / 下载技能包 |
| GET / POST | `/api/avatar` | 读取 / 更换头像 |

---

## 数据与隐私

- 所有上传、计算、生成都在你的电脑本地完成，服务只监听 `127.0.0.1`。
- 仓库不包含任何真实业务数据：`workbench/runs/`、`auth.json`、`sessions.json`、`skill_manifest.json` 均被忽略；`tests/samples/` 为合成样例。
- AI 输出结果仅作效率辅助，入账前请按财务制度人工复核。
