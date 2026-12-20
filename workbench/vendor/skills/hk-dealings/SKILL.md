---
name: hk-dealings
description: 根据香港佳友银行流水 Excel 生成金蝶凭证导入工作簿（深圳佳友/佳希亚/北极燕鸥三家主体各一份）。当用户提供银行日记账流水（含"所属公司主体""凭证号""金蝶编码""收入金额""支出金额""币种"等列）并要求生成金蝶凭证导入模板、代收代付凭证、或按公司主体拆分凭证时使用本 skill。适用于"USD银行日记账""香港佳友代收代付"类流水表。
agent_created: true
---

# HK-dealings（香港佳友银行流水 → 金蝶凭证导入）

## 用途

把银行流水 Excel 按既定业务规则转换成金蝶凭证导入工作簿：为「深圳佳友」「佳希亚」「北极燕鸥」三家主体各生成一份 `.xlsx`，每份含「凭证列表#2026年」和「汇率填写面板」两个 sheet。生成过程完全确定，由脚本完成，避免逐次手工重组规则。

完整业务规则、字段映射、样例值见 `references/business_rules.md`；面向用户的操作说明见 `README.md`。

## 何时使用

- 用户上传/指定银行流水 Excel（如 `USD银行日记账-11月合并报告.xlsx`），要求"生成凭证导入模板/金蝶凭证/代收代付凭证"。
- 用户要求按公司主体拆分凭证、按金蝶编码匹配客户/供应商、按币种做 12210302 汇总、标记需人工调整的行等。
- 用户说"按上面的工作流程生成"且上下文指向本流程。

若用户只是读取/查询银行流水内容而非生成凭证，本 skill 不适用。

## 环境依赖

- Python 3 且已安装 `openpyxl`
- Node.js
- WorkBuddy 桌面端常驻的本机 `editor_sdk` 服务（`buildxlsx.mjs` 引擎通过它创建工作簿并计算公式，address 默认由宿主注入；连不上时先确认桌面端在运行）

## 快速使用（一键）

执行主编排脚本，传入源流水与输出目录：

```bash
python3 <skill目录>/scripts/run.py <银行流水.xlsx> <输出目录> \
  [--sheet <sheet名>] [--period <2026年12月>]
```

- `--sheet`：可选，默认自动选择名称含"香港佳友"的 sheet，否则取第一个 sheet。
- `--period`：可选，默认从流水日期列（B 列）自动判断年月；一般无需指定。

脚本自动完成四步并打印每步结果：数据准备 → 生成 spec → 构建 xlsx → 全量校验。输出文件名固定为 `<公司>_凭证导入模板.xlsx`，若目标已存在会先备份到输出目录下的 `.hk-dealings-work/backup_<时间戳>/`。

示例：
```bash
python3 ~/.workbuddy/skills/hk-dealings/scripts/run.py \
  "/Users/me/Desktop/USD银行日记账-12月合并报告.xlsx" \
  "/Users/me/Desktop/凭证输出"
```

## 分步使用（需要调整中间产物时）

按顺序执行：

1. **数据准备** — 提取目标主体行、拆分混合主体、回填金蝶编码、判断年月，产出 `vouchers.json`：
   ```bash
   python3 scripts/prepare_data.py <银行流水.xlsx> <工作目录>/vouchers.json [--sheet <sheet名>]
   ```

2. **生成 spec** — 由 `vouchers.json` 生成三家公司的 spec 文件：
   ```bash
   node scripts/gen_specs.mjs <工作目录>/vouchers.json <工作目录>
   ```

3. **构建工作簿** — 对每个 spec 构建 xlsx（引擎不覆盖已有文件，输出路径须不存在）：
   ```bash
   node scripts/buildxlsx.mjs <工作目录>/spec_深圳佳友.mjs <输出目录>/深圳佳友_凭证导入模板.xlsx
   ```
   三家主体分别执行。

4. **校验** — 全量校验生成结果：
   ```bash
   python3 scripts/verify.py <输出目录> --period <2026年12月>
   ```

## 关键业务规则速览

- 仅处理「所属公司主体」精确等于三家主体的行；主体字段含两个以上公司名的行按金额拆分到对应公司，并在凭证中整行标橙红底纹、面板提示需调整行数。
- 科目按金蝶编码类型定：客户/KH → 112202 应收账款_外部；供应商/GYS → 220202 应付账款_外部；对方科目统一 12210302 按币种汇总。
- 客户列(K)填 KH 编码、供应商列(L)填 GYS 编码（取金蝶编码 `-` 后部分）。
- 日期列文本型 `yyyy-mm-dd`、黄色留空（调整行用标记色）；凭证字/号取流水凭证号 `-` 后数字；附件数 0；分录序号按凭证号 COUNTIF；摘要取第二个摘要列（P 列）。
- 汇率面板币别顺序 RMB/AUD/CAD/EUR/GBP/HKD/JPY/USD，黄色格手填；借/贷金额 = ROUND(原币金额 × 汇率, 2)。
- 汇总行摘要含动态年月（如"2026年12月香港佳友代付EUR明细"），年月取自流水日期列。

完整规则与字段映射见 `references/business_rules.md`。

## 修改规则时

- 调整主体清单：改 `scripts/prepare_data.py` 与 `scripts/gen_specs.mjs` 中的 `COMPANIES`。
- 调整科目/辅助核算映射：改 `scripts/gen_specs.mjs` 的 `acctOf()` 与 `makeRow()`。
- 调整面板币别顺序：改 `scripts/gen_specs.mjs` 的 `ALL_CUR`（同时确认 `RATE_RANGE` 行数与之匹配）。
- 调整样式/标记色：改 `scripts/gen_specs.mjs` 的 styles 及 `scripts/verify.py` 的 `MARK`/`YEL` 常量。

## 资源

- `scripts/run.py` — 主编排，一键跑完整流程
- `scripts/prepare_data.py` — 数据准备（提取/拆分/编码回填/年月判断）
- `scripts/gen_specs.mjs` — 生成三份 spec
- `scripts/buildxlsx.mjs` — 工作簿构建引擎（依赖本机 editor_sdk）
- `scripts/verify.py` — 全量校验脚本
- `references/business_rules.md` — 完整业务规则、字段映射、样例
- `README.md` — 面向用户的说明文档
