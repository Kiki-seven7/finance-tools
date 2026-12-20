---
name: vn-invoice-extract
description: 从按付款流水命名的文件夹（内含越南发票 PDF）批量抓取正式增值税发票（HÓA ĐƠN GIÁ TRỊ GIA TĂNG / VAT INVOICE）的 10 个字段，生成含「越南发票汇总」「越南发票抓取明细」两个 sheet 的 Excel 结果。当用户提供付款文件夹（名称形如"20261113支付VND8351576-FKBPI26110522"）并要求抓取越南发票、核对发票含税合计与支付 VND 金额、汇总付款流水开票情况时使用本 skill。
agent_created: true
---

# vn-invoice-extract（越南付款文件夹 → 正式发票抓取结果）

## 用途

输入一个包含多个付款流水文件夹的目录（每个文件夹下是该笔付款的 PDF 附件：付款申请单、PROFORMA、账单、提单、正式增值税发票等），自动：

1. 提取全部 PDF 文字；
2. 只挑出**正式增值税发票**，抓取 10 个字段；
3. 按付款流水汇总并核对含税合计与「支付VND」金额；
4. 生成一份 `.xlsx`，含两个 sheet：**「越南发票汇总」在前，「越南发票抓取明细」在后**。

完整业务规则、字段格式、解析兼容写法见 `references/business_rules.md`；面向使用者的说明文档见 `README.md`。

## 何时使用

- 用户给出一个目录（或上传文件夹），每个子文件夹名为 `YYYYMMDD支付VND<金额>-<流水号>`，要求"抓取越南发票""汇总发票数据""核对支付金额与发票金额"。
- 用户要求沿用"越南发票抓取"流程生成结果表或再次核对新一批付款流水。

不适用：只需要识别单张/两张越南发票截图信息（直接视觉读取即可）；或非越南发票场景。

## 环境依赖

- Python 3（抓取与校验需 `openpyxl`：`pip install openpyxl`；其余为标准库）
- Node.js
- WorkBuddy 桌面端运行中：
  - `workbuddy-pdf` 引擎（`scripts/extract_text.py` 通过它提取 PDF 文本；路径可用环境变量 `WORKBUDDY_PDF_RUN` 指定 `run.sh`）。引擎崩溃/空输出时，macOS 上自动回退：`scripts/macos_pdf_text.js`（系统 PDFKit 取文本 → 扫描件用 Vision OCR 并按版面坐标重组行），无需额外安装；回退也失败才进人工补录流程。
  - 本机 `editor_sdk` 服务（`scripts/buildxlsx.mjs` 通过它创建工作簿）

## 快速使用（一键）

```bash
python3 ~/.workbuddy/skills/vn-invoice-extract/scripts/run.py <付款根目录> <输出目录> \
  [--manual manual.json] [--name 结果文件名.xlsx]
```

- 默认输出 `<输出目录>/越南发票抓取结果.xlsx`；同名旧文件自动备份到 `<输出目录>/.vn-invoice-work/backup_<时间戳>/`。
- 中间产物在 `<输出目录>/.vn-invoice-work/`（`txt/`、`manual.json`、`invoices.json`、`display_rows.json`、`spec.mjs`）。
- 其他可选参数：`--skip-extract`（复用已有 txt）、`--force-extract`（强制重提）、`--allow-pending`（存在未人工补录的失败 PDF 也继续）。

脚本依次执行：提取 PDF 文本 → 识别/解析 → 生成两表行数据 → 构建 xlsx → 全量校验（打印 `[PASS]`）。

## 关键：提取失败的 PDF（自动回退失败后）才需人工补录

`workbuddy-pdf` 偶尔会对个别 PDF 段错误（exit 139 / -11）。`extract_text.py` 会依次尝试：引擎 → macOS PDFKit 文本提取 → 扫描件 PDFKit 渲染 + Vision OCR（按坐标重组行）。**只有三者都失败**才会写入 `pending_manual.json` 并由 `run.py` 中止列出，不能当成"无发票"：

1. 用图片方式读取该 PDF：
   ```bash
   sh "/Applications/WorkBuddy.app/Contents/Resources/app.asar.unpacked/resources/plugins/workbuddy-builtin/skills/workbuddy-pdf/scripts/run.sh" <pdf> <目录>/out.png -f png --dpi 150 -q
   # 若引擎同样崩溃，改用系统自带 sips 转 PNG 后逐页查看：
   # sips -s format png <pdf> --out <目录>/page%d.png
   ```
   用图片查看工具逐页读取发票内容（也可直接查看 PDF 页面）。
2. 把 10 个字段写入 `manual.json`（放在工作目录或任意位置后用 `--manual` 传入）。支持两种写法：
   - 对象数组：`[{"rel": "付款文件夹/xxx.pdf", "serialRaw": "...", ...}]`
   - 对象映射：`{"付款文件夹/xxx.pdf": { ...字段... }}`
   - 格式示例见 `references/manual_example.json`；字段：`serialRaw`（如 `1C26TMH`）、`invoiceNo`（如 `00173023`）、`date`（`yyyy-mm-dd`）、`seller`、`sellerTax`、`buyer`、`buyerTax`、`net`、`vat`、`gross`。
   - 若确认该 PDF 不是正式发票：`{"rel": "...", "formal": false}`。
3. 重跑 `run.py`（默认复用已提取 txt，只重新解析与构建）。

## 核心业务规则速览

- **只取正式发票**：正文含 `GIÁ TRỊ GIA TĂNG`（或 `GIA TRỊ GIA TĂNG`）；排除付款申请单、PROFORMA、INVOICE 账单副本、提单。
- **10 个字段**：购买方、购买方税号、开票方、开票方税号、发票号、发票日期、不含税发票金额、税额、含税发票金额、付款流水（= 文件夹名）。
- **发票号**：序列号后六位 + `-` + 发票号（去前导 0 后左补 0 至 8 位），如 `C26TCA-00029691`。
- **发票日期**：`yyyy-mm-dd`；金额为 VND 纯整数。
- **购买方默认**：`CÔNG TY TNHH BEST PARTNER INTERNATIONAL FREIGHT FORWARDERS VIỆT NAM`，税号 `0317915454`；开票方为文本首行公司名，税号为第一个非购买方税号（分行税号 `...-002` 截取前 10 位）。
- **金额对比**：同一付款文件夹下**所有正式发票含税合计** vs 文件夹名中 `支付VND` 后的金额；不一致（或文件名无该金额）→ 该文件夹所有记录 `mismatch`。
- **明细表**：每张正式发票一行（12 列，末列「金额不一致标记」是/空，无备注列）；金额不一致整行红 `#FFC7CE`，同一流水多张正式发票整行黄橙 `#FFEB9C`，其余不标色。
- **汇总表**：每个付款流水一行（9 列：序号、银行流水、发票号、开票方税号、开票方、不含税金额、税额、含税金额、备注）；多张发票时发票号同格换行、备注「共N张正式发票」并调高行高；无正式发票备注「无发票」、金额列留空；**仅金额不一致整行标红，多张发票/无发票/正常行均不标色**。

完整规则与解析兼容写法见 `references/business_rules.md`。

## 分步使用（需检查或调整中间产物时）

```bash
S=~/.workbuddy/skills/vn-invoice-extract/scripts
W=/path/to/输出目录/.vn-invoice-work

python3 $S/extract_text.py <付款根目录> $W             # -> $W/txt/、pending_manual.json、meta.json
python3 $S/parse.py $W --manual manual.json            # -> $W/invoices.json
python3 $S/build_rows.py $W/invoices.json $W/display_rows.json
cp $S/spec.mjs $W/spec.mjs
VN_DISPLAY_ROWS=$W/display_rows.json node $S/buildxlsx.mjs $W/spec.mjs <输出>/结果.xlsx
python3 $S/verify.py <输出>/结果.xlsx --expect-detail N --expect-summary M
```

## 修改规则时

| 要改什么 | 改哪里 |
|---|---|
| 购买方默认名称/税号 | `scripts/parse.py` 顶部 `DEFAULT_BUYER`、`DEFAULT_BUYER_TAX` |
| 正式发票判定关键词 | `scripts/parse.py` 的 `is_formal_text()` |
| 文件夹"支付VND"金额匹配规则 | `scripts/parse.py` 的 `PAY_RE` |
| 发票号拼接位数规则 | `scripts/parse.py` 中 `invoiceField` 组装处 |
| 备注文案 / 行高 / 标记分类 | `scripts/build_rows.py` |
| 颜色、列宽、sheet 顺序与列顺序 | `scripts/spec.mjs` |
| 校验项 | `scripts/verify.py` |

改完后用真实付款目录跑一遍 `run.py` 确认输出 `[PASS]`。

## 资源

- `scripts/run.py` — 一键编排（提取 → 解析 → 行数据 → 构建 → 校验）
- `scripts/extract_text.py` — 批量 PDF 文本提取与失败登记
- `scripts/parse.py` — 正式发票识别、10 字段解析、金额对比
- `scripts/build_rows.py` — 汇总表与明细表行数据生成（含备注/标记/行高）
- `scripts/spec.mjs` — 工作簿样式与布局模板（读 `VN_DISPLAY_ROWS`）
- `scripts/buildxlsx.mjs` — 工作簿构建引擎（依赖本机 editor_sdk）
- `scripts/verify.py` — 全量校验脚本
- `references/business_rules.md` — 完整业务规则、字段格式、解析写法、样例
- `references/manual_example.json` — 人工补录 manual.json 格式示例
- `README.md` — 面向使用者的说明文档
