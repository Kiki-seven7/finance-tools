# HK-dealings 使用说明

把香港佳友银行流水 Excel 一键转换成金蝶凭证导入工作簿。本 skill 内置全部业务规则，无需每次重新说明规则。

---

## 一、它能做什么

给定一份银行流水（含"所属公司主体 / 凭证号 / 金蝶编码 / 收入金额 / 支出金额 / 币种 / 摘要"等列），自动生成 **三份** 金蝶凭证导入工作簿：

- `深圳佳友_凭证导入模板.xlsx`
- `佳希亚_凭证导入模板.xlsx`
- `北极燕鸥_凭证导入模板.xlsx`

每份工作簿含两个 sheet：

| Sheet | 内容 |
|---|---|
| 凭证列表#2026年 | 25 列金蝶凭证数据，含支出凭证、收入凭证两套分录 |
| 汇率填写面板 | 8 种币别的汇率手填区 + 需调整行数提示 |

---

## 二、环境要求

1. Python 3，已安装 `openpyxl`（`pip install openpyxl`）
2. Node.js
3. WorkBuddy 桌面端正在运行（生成引擎依赖其本机 `editor_sdk` 服务）

---

## 三、最简用法（推荐）

只需一条命令：

```bash
python3 ~/.workbuddy/skills/hk-dealings/scripts/run.py \
  <银行流水.xlsx路径> <输出目录>
```

例如：

```bash
python3 ~/.workbuddy/skills/hk-dealings/scripts/run.py \
  "/Users/me/Desktop/USD银行日记账-12月合并报告.xlsx" \
  "/Users/me/Desktop/凭证输出"
```

命令会依次完成：数据准备 → 生成 spec → 构建三份工作簿 → 全量校验，并在控制台打印每步结果和最终校验结论（`=== 全部通过 ===`）。

### 可选参数

| 参数 | 说明 |
|---|---|
| `--sheet <名称>` | 指定数据 sheet；不指定时自动找名称含"香港佳友"的 sheet，否则用第一个 |
| `--period <2026年12月>` | 覆盖年月；默认从流水日期列自动判断 |

### 输出

- 三份 `<公司>_凭证导入模板.xlsx` 写入指定输出目录。
- 若目标文件已存在，旧版自动备份到 `<输出目录>/.hk-dealings-work/backup_<时间戳>/`，不会覆盖丢失。
- 中间产物（vouchers.json、spec 文件）保留在 `<输出目录>/.hk-dealings-work/`，便于排查。

---

## 四、生成后需要人工做的事

1. **填汇率**：在每份工作簿的「汇率填写面板」B4:B11 黄色格中填写本月汇率（RMB/AUD/CAD/EUR/GBP/HKD/JPY/USD）。借/贷金额会自动按 `原币金额 × 汇率` 计算。
2. **填日期**：在「凭证列表#2026年」A 列填 `yyyy-mm-dd` 格式日期（黄色空格）。
3. **核对标红行**：整行标橙红色的行是"所属公司主体涉及两个以上公司、按金额拆分"的流水，需人工核对金额归属；面板会显示"共有 N 行要调整"。

---

## 五、内置规则摘要

- 仅处理主体为 **深圳佳友 / 佳希亚 / 北极燕鸥** 的流水；其他主体不参与。混合主体行按金额拆分并标记。
- 科目按金蝶编码类型：客户/KH → `112202 应收账款_外部`；供应商/GYS → `220202 应付账款_外部`；对方科目统一 `12210302 其他应收款_往来_BEST PARTNER LOGISTICS (HK) LIMITED`（按币种汇总）。
- 客户列填 KH 编码、供应商列填 GYS 编码（取金蝶编码 `-` 后部分）。
- 凭证字/号取流水凭证号 `-` 后数字；附件数 0；分录序号按凭证号编号；摘要取第二个摘要列。
- 汇率面板币别顺序固定为 RMB/AUD/CAD/EUR/GBP/HKD/JPY/USD，其他币别追加在后。
- 汇总行摘要含动态年月（从流水日期判断），如 `2026年12月香港佳友代付EUR明细`。

完整规则与字段映射见 `references/business_rules.md`。

---

## 六、分步执行（高级）

需要检查或调整中间产物时，可分别执行：

```bash
# 1. 数据准备 -> vouchers.json
python3 scripts/prepare_data.py <银行流水.xlsx> <工作目录>/vouchers.json [--sheet <名称>]

# 2. 生成 spec
node scripts/gen_specs.mjs <工作目录>/vouchers.json <工作目录>

# 3. 构建工作簿（三家分别执行，输出路径须不存在）
node scripts/buildxlsx.mjs <工作目录>/spec_深圳佳友.mjs <输出目录>/深圳佳友_凭证导入模板.xlsx
node scripts/buildxlsx.mjs <工作目录>/spec_佳希亚.mjs <输出目录>/佳希亚_凭证导入模板.xlsx
node scripts/buildxlsx.mjs <工作目录>/spec_北极燕鸥.mjs <输出目录>/北极燕鸥_凭证导入模板.xlsx

# 4. 校验
python3 scripts/verify.py <输出目录> --period <2026年12月>
```

---

## 七、规则变更指引

| 要改什么 | 改哪个文件 |
|---|---|
| 参与的公司主体 | `scripts/prepare_data.py`、`scripts/gen_specs.mjs` 的 `COMPANIES` |
| 科目/辅助核算映射 | `scripts/gen_specs.mjs` 的 `acctOf()` |
| 面板币别顺序 | `scripts/gen_specs.mjs` 的 `ALL_CUR`（同步 `RATE_RANGE`） |
| 标记色/日期色 | `scripts/gen_specs.mjs` 的 styles 与 `scripts/verify.py` 的 `MARK`/`YEL` |
| 业务规则文档 | `references/business_rules.md` |

改完后建议用真实流水跑一遍 `run.py` 并用 `verify.py` 校验。
