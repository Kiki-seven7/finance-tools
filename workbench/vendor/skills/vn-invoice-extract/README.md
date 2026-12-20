# vn-invoice-extract 使用说明

把一批「付款流水文件夹」（每笔付款一个文件夹，内含付款申请单、形式发票、账单、提单、正式增值税发票等 PDF）一键整理成一张越南发票抓取结果工作簿：只抓正式增值税发票，核对每笔付款的发票含税合计是否等于支付金额。

---

## 一、它能做什么

给定一个付款根目录（每个子文件夹名形如 `20261113支付VND8351576-FKBPI26110522`），自动：

1. 批量提取全部 PDF 文本；
2. 只保留**正式增值税发票**（正文含 `GIÁ TRỊ GIA TĂNG` / `VAT INVOICE`），排除付款申请单、PROFORMA、账单副本、提单；
3. 抓取 10 个字段（购买方、购买方税号、开票方、开票方税号、发票号、发票日期、不含税发票金额、税额、含税发票金额、付款流水）；
4. 同一付款流水下所有正式发票的**含税合计**与文件夹名里的 `支付VND` 金额比对；
5. 生成一份 `.xlsx`，包含两个工作表（汇总表在前）：

| 顺序 | Sheet 名 | 行数 | 内容 |
|---|---|---|---|
| 1 | 越南发票汇总 | 表头 + 每笔付款流水 1 行 | 序号、银行流水、发票号（同格换行）、开票方税号、开票方、不含税金额、税额、含税金额、备注；**仅金额不一致整行标红** |
| 2 | 越南发票抓取明细 | 表头 + 每张正式发票 1 行 | 序号、购买方、购买方税号、开票方、开票方税号、发票号、发票日期、不含税发票金额、税额、含税发票金额、付款流水、金额不一致标记（无备注列） |

---

## 二、环境要求

1. Python 3，且已安装 `openpyxl`（`pip install openpyxl`）
2. Node.js
3. WorkBuddy 桌面端正在运行（PDF 文本提取用自带 `workbuddy-pdf` 引擎；工作簿生成用本机 `editor_sdk` 服务）；macOS 上引擎崩溃时会自动回退到系统 PDFKit / Vision OCR（无需额外安装）

---

## 三、最简用法（推荐）

```bash
python3 ~/.workbuddy/skills/vn-invoice-extract/scripts/run.py \
  <付款根目录> <输出目录>
```

例如：

```bash
python3 ~/.workbuddy/skills/vn-invoice-extract/scripts/run.py \
  "/Users/me/Downloads/下载文件_越南申请单/20261204" \
  "/Users/me/Desktop/越南发票输出"
```

命令依次执行 **提取文本 → 识别解析 → 生成行数据 → 构建工作簿 → 全量校验**，最后打印：

```
[PASS] /…/越南发票抓取结果.xlsx
  汇总 43 行（多张发票 4、金额不一致标红 2、无发票 4）
  明细 56 行
```

### 参数

| 参数 | 说明 |
|---|---|
| `--manual <文件>` | 人工补录的发票 JSON（见第四节）；同时会同步到工作目录 `manual.json`，下次自动复用 |
| `--name <文件名.xlsx>` | 自定义输出文件名，默认 `越南发票抓取结果.xlsx` |
| `--skip-extract` | 跳过 PDF 文本提取，复用工作目录已有 `txt/` |
| `--force-extract` | 强制重新提取全部 PDF 文本 |
| `--allow-pending` | 即使仍有提取失败且未补录的 PDF 也继续生成（不推荐） |

### 输出位置

- 结果文件：`<输出目录>/越南发票抓取结果.xlsx`；若同名文件已存在，旧版自动移到工作目录的 `backup_<时间戳>/` 后再生成。
- 中间产物：`<输出目录>/.vn-invoice-work/`
  - `txt/`：每份 PDF 的提取文本与 `index.tsv`（序号 → 相对路径）
  - `pending_manual.json`：提取失败、需要人工读取的 PDF 清单
  - `manual.json`：人工补录内容
  - `invoices.json`：解析后的 56 张发票记录及金额比对结果
  - `display_rows.json`：两张表的行数据
  - `spec.mjs`：本次构建用的工作簿布局配置

---

## 四、遇到提取失败的 PDF（自动回退 → 人工补录）

PDF 提取引擎偶尔对个别文件崩溃（退出码 139 / -11，常见于某些 C26TMH 票据）。脚本**不会**把这种文件当作"无发票"：在 macOS 上会先自动回退——先用系统 PDFKit 取文本（可救回绝大多数崩溃的电子发票），仍无文本层则渲染页面并用 Vision OCR 按版面坐标重组行；回退也失败的文件才会中止并列出清单：

```
=== 存在提取失败且未人工补录的 PDF，已中止 ===
  #70 20261123支付VND6699586-FKBPIVN26110077/C26TMH-00173023-TZW8CMYJ3F6-DPH.pdf (exit=-11)
```

处理步骤：

1. 把该 PDF 转成图片逐页查看：
   ```bash
   sh "/Applications/WorkBuddy.app/Contents/Resources/app.asar.unpacked/resources/plugins/workbuddy-builtin/skills/workbuddy-pdf/scripts/run.sh" \
     "<pdf路径>" "<临时目录>/out.png" -f png --dpi 150 -q
   # 引擎对该 PDF 同样崩溃时，改用系统 sips：
   # sips -s format png "<pdf路径>" --out "<临时目录>/page%d.png"
   ```
2. 将读到的字段写入 `manual.json`（格式示例：`references/manual_example.json`）：

   ```json
   {
     "20261123支付VND6699586-FKBPIVN26110077/C26TMH-00173023-TZW8CMYJ3F6-DPH.pdf": {
       "serialRaw": "1C26TMH",
       "invoiceNo": "00173023",
       "date": "2026-11-23",
       "seller": "CÔNG TY TNHH YANG MING SHIPPING (VIỆT NAM) - CHI NHÁNH TẠI THÀNH PHỐ HỒ CHÍ MINH",
       "sellerTax": "0313316562",
       "buyer": "CÔNG TY TNHH BEST PARTNER INTERNATIONAL FREIGHT FORWARDERS VIỆT NAM",
       "buyerTax": "0317915454",
       "net": 6364607,
       "vat": 334979,
       "gross": 6699586
     }
   }
   ```
   也可以用数组写法：`[{"rel": "相对路径", ...同上字段...}]`。确认某些失败 PDF 不是正式发票时写 `{"rel": "相对路径", "formal": false}` 即可跳过。
3. 带上 `--manual` 重跑：
   ```bash
   python3 ~/.workbuddy/skills/vn-invoice-extract/scripts/run.py <付款根目录> <输出目录> --manual /path/manual.json
   ```

> 说明：`发票号` 列由 `serialRaw` 后 6 位 + `-` + `invoiceNo` 去前导 0 后左补 0 至 8 位自动拼出，例如 `1C26TMH` + `00173023` → `C26TMH-00173023`、`1C26TCA` + `00029691` → `C26TCA-00029691`。`manual.json` 里只需填发票原文的 `serialRaw` 与 `invoiceNo`，无需自己拼 `发票号`。

---

## 五、输出规则摘要

### 明细表「越南发票抓取明细」

- 每张正式发票一行，按 PDF 在付款目录中的相对路径排序（即按付款文件夹顺序）。
- 列：序号、购买方、购买方税号、开票方、开票方税号、发票号、发票日期（`yyyy-mm-dd`）、不含税发票金额、税额、含税发票金额、付款流水、金额不一致标记（`是` / 空）。
- 整行着色：
  - **金额不一致**：整行浅红 `#FFC7CE`，深红字 `#9C0006`；
  - **同一付款流水有多张正式发票**：整行黄橙 `#FFEB9C`，深棕字 `#9C6500`；
  - 其余不标色。
- 金额列格式 `#,##0`（VND 无小数），表头蓝底白字加粗，冻结首行、首列，带筛选。

### 汇总表「越南发票汇总」

- 每笔付款流水一行（43 个文件夹 → 43 行），按文件夹名排序。
- 列：序号、银行流水（文件夹名）、发票号（多张时同一单元格内每张一行）、开票方税号、开票方、不含税金额、税额、含税金额、备注。
- 多张发票：发票号单元格内换行显示全部发票号，并自动调高该行行高；备注 `共N张正式发票`。
- 无正式发票：备注 `无发票`，发票号/开票方/金额列留空。
- 单张发票：备注留空，发票号单元格单行。
- **着色：仅"含税合计 ≠ 支付VND金额"的行整行浅红（`#FFC7CE`/`#9C0006`）；多张发票、无发票、正常行一律不标色。**

### 其他规则

- **正式发票判定**：提取文本包含 `GIÁ TRỊ GIA TĂNG`（或 `GIA TRỊ GIA TĂNG`）；付款申请单、PROFORMA、账单副本、提单、INVOICE 附件不入选。
- **购买方**：统一 `CÔNG TY TNHH BEST PARTNER INTERNATIONAL FREIGHT FORWARDERS VIỆT NAM`，税号 `0317915454`。
- **开票方**：取发票文本首行公司名；税号为文本中第一个非 `0317915454` 的 `Mã số thuế`（分行后缀 `...-002` 只取前 10 位主码）。
- **金额**：取合计行最后 3 个金额（不含税 / 税额 / 含税），自动去掉越南数字的 `.` 千分位。
- **金额对比**：文件夹名下全部正式发票含税合计与文件夹名 `支付VND(\d+)-` 数字比较；不相等或无此数字 → 该文件夹 `mismatch`。

更细的解析规则、兼容写法和样例见 `references/business_rules.md`。

---

## 六、最近一次运行基线（43 个文件夹 / 160 份 PDF）

- 正式发票 **56** 张（53 张文本识别 + 3 张 C26TMH 引擎崩溃改视觉读取补录）。
- 汇总表 **43** 行、明细表 **56** 行。
- 金额不一致 **2** 笔：
  - `20261118支付VND400000-FKBPIVN26110067`：发票含税 6,440,000 vs 支付 400,000；
  - `20261127支付VND7753680-FKBPIVN26110109`：发票含税 6,465,680 vs 支付 7,753,680。
- 无正式发票 **4** 笔：`20261116支付VND6440000-FKBPIVN26110050`、`20261127支付VND12129320-FKBPIVN26110131`、`20261127支付VND12299172-FKBPIVN26110136`、`20261127支付VND6699586-FKBPIVN26110122`。
- 多张正式发票 **4** 笔（3 / 6 / 5 / 7 张）：`20261113支付VND8351576-FKBPI26110522`、`20261118支付VND10272919-FKBPI26110884`、`20261123支付VND10263155-FKBPI26111106`、`20261123支付VND12174735-FKBPI26110996`。

用同一批素材通过本 skill 重新生成的结果与已交付的《越南发票抓取结果_20261220_135124.xlsx》逐格一致（单元格值、填充色、列宽、行高差异均为 0）。

---

## 七、分步执行（高级）

需要查看或手工调整中间产物时：

```bash
S=~/.workbuddy/skills/vn-invoice-extract/scripts
W=/path/to/输出目录/.vn-invoice-work

python3 $S/extract_text.py <付款根目录> $W            # 1. 提取文本
python3 $S/parse.py $W --manual manual.json           # 2. 解析 + 金额比对 -> invoices.json
python3 $S/build_rows.py $W/invoices.json $W/display_rows.json   # 3. 行数据
cp $S/spec.mjs $W/spec.mjs
VN_DISPLAY_ROWS=$W/display_rows.json node $S/buildxlsx.mjs $W/spec.mjs <输出>/结果.xlsx   # 4. 构建
python3 $S/verify.py <输出>/结果.xlsx --expect-detail 56 --expect-summary 43               # 5. 校验
```

注意：`buildxlsx.mjs` 不会覆盖已存在文件，输出路径须不存在（或先移走旧文件）。

---

## 八、常见问题

| 现象 | 处理 |
|---|---|
| 中止提示「存在提取失败且未人工补录的 PDF」 | 按第四节视觉读取并写 `manual.json`，带 `--manual` 重跑 |
| 提示未找到 workbuddy-pdf 引擎 | 确认 WorkBuddy 桌面端已安装，或设置环境变量 `WORKBUDDY_PDF_RUN` 指向其 `run.sh` |
| 工作簿生成报 editor_sdk 连接失败 | 确认 WorkBuddy 桌面端正在运行后重试 |
| 某笔付款被标红但明细金额看起来正常 | 检查该文件夹名里的 `支付VND` 金额是否与全部正式发票含税合计一致（可能文件夹名写错、漏票或多票） |
| 想把某张识别错误的发票改为手工值 | 在 `manual.json` 中以该 PDF 相对路径为 key 写入整组字段，重跑即可覆盖自动解析结果 |
| 某 PDF 确实不是正式发票却被报失败 | 在 `manual.json` 写 `{"rel": "相对路径", "formal": false}` 后重跑 |

---

## 九、规则变更指引

| 要改什么 | 改哪里 |
|---|---|
| 购买方默认名称 / 税号 | `scripts/parse.py` 顶部 `DEFAULT_BUYER`、`DEFAULT_BUYER_TAX` |
| 正式发票识别关键词 | `scripts/parse.py` → `is_formal_text()` |
| 付款文件夹名金额匹配规则 | `scripts/parse.py` → `PAY_RE` |
| 发票号拼接格式 | `scripts/parse.py` → `invoiceField` 组装处 |
| 备注文案 / 多张发票行高 / 标记分类 | `scripts/build_rows.py` |
| 颜色、列宽、sheet 顺序与列顺序 | `scripts/spec.mjs` |
| 校验项 | `scripts/verify.py` |
| 业务规则文档 | `references/business_rules.md` |

改完后建议用同一批付款目录重跑 `run.py`，确认校验输出 `[PASS]`。
