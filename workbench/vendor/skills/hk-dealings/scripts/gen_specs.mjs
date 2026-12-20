import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

// 用法: node gen_specs.mjs <vouchers.json> <输出目录>
// 输出 <输出目录>/spec_<公司>.mjs
const DATA_PATH = process.argv[2];
const OUT_DIR = process.argv[3];
if (!DATA_PATH || !OUT_DIR) {
  console.error('用法: node gen_specs.mjs <vouchers.json> <输出目录>');
  process.exit(1);
}
const DATA = JSON.parse(readFileSync(DATA_PATH, 'utf8'));
const COMPANIES = ['深圳佳友', '佳希亚', '北极燕鸥'];
const LABEL = { '深圳佳友': '香港佳友', '佳希亚': '佳希亚', '北极燕鸥': '北极燕鸥' };
const CUR_ORDER = ['EUR', 'GBP', 'HKD', 'AUD', 'RMB', 'USD', 'CAD'];
// 汇率面板币别顺序按用户指定：RMB, AUD, CAD, EUR, GBP, HKD, JPY, USD；数据外的币别追加在后
const ALL_CUR = ['RMB', 'AUD', 'CAD', 'EUR', 'GBP', 'HKD', 'JPY', 'USD'];

const HEADERS = [
  '日期','凭证字','凭证号','附件数','分录序号','摘要','科目代码','科目名称',
  '借方金额','贷方金额','客户','供应商','职员','项目','部门','存货',
  '自定义辅助核算类别','自定义辅助核算编码','自定义辅助核算类别1','自定义辅助核算编码1',
  '数量','单价','原币金额','币别','汇率'
];

const RATE_RANGE = "'汇率填写面板'!$A$4:$B$11";
const rateF = (r) => `=IFERROR(IF(VLOOKUP(X${r},${RATE_RANGE},2,0)=0,"",VLOOKUP(X${r},${RATE_RANGE},2,0)),"")`;
const amtF  = (r) => `=IF(OR(Y${r}="",W${r}=""),"",ROUND(W${r}*Y${r},2))`;
const seqF  = (r) => `=COUNTIF($C$2:C${r},C${r})`;

function blankDate(isAdjust) {
  return { v: null, style: isAdjust ? 'adj_ydate' : 'ydate', format: '@' };
}

// 科目按金蝶编码类型决定：客户/KH -> 112202 应收账款_外部；供应商/GYS -> 220202 应付账款_外部
function acctOf(kingdee) {
  return (kingdee && kingdee.type === 'customer')
    ? { code: '112202', name: '应收账款_外部' }
    : { code: '220202', name: '应付账款_外部' };
}

function makeRow(r, meta, abstract, code, name, debit, amount, currency, style, kingdee, isAdjust) {
  const row = new Array(25).fill(null);
  const S = (s) => isAdjust ? 'adj_' + s : s;       // 混合主体拆分行用醒目标记样式
  const moneyStyle = S('money');
  row[0] = blankDate(isAdjust);                      // 日期列空白、文本型；调整行用标记色
  row[1] = { v: meta.字, style: S(style) };
  row[2] = { v: meta.号, style: S(style) };
  row[3] = { v: '0', style: S(style) };
  row[4] = { f: seqF(r), style: S(style) };
  row[5] = { v: abstract, style: S(style) };
  row[6] = { v: code, style: S(style) };
  row[7] = { v: name, style: S(style) };
  row[8] = debit ? { f: amtF(r), style: moneyStyle } : (isAdjust ? { v: null, style: moneyStyle } : null);
  row[9] = !debit ? { f: amtF(r), style: moneyStyle } : (isAdjust ? { v: null, style: moneyStyle } : null);
  // K列(10)=客户, L列(11)=供应商：按金蝶编码类型填入"-"后面的编码
  let kCell = isAdjust ? { v: null, style: S(style) } : null;
  let lCell = isAdjust ? { v: null, style: S(style) } : null;
  if (kingdee && kingdee.code) {
    if (kingdee.type === 'customer') kCell = { v: kingdee.code, style: S(style) };
    else if (kingdee.type === 'supplier') lCell = { v: kingdee.code, style: S(style) };
  }
  row[10] = kCell;
  row[11] = lCell;
  for (let i = 12; i <= 21; i++) row[i] = isAdjust ? { v: null, style: S(style) } : null;
  row[22] = { v: amount, style: moneyStyle };
  row[23] = { v: currency, style: S(style) };
  row[24] = { f: rateF(r), style: S('rate') };
  return row;
}

function buildCompany(company) {
  const c = DATA.companies[company];
  const meta = DATA.voucherMeta[company];
  const rows = [];
  rows.push(HEADERS.map(h => ({ v: h, style: 'th' })));

  function emit(direction) {
    const details = c[direction];
    const m = meta[direction];
    if (!m.号) return;
    const byCur = {};
    for (const d of details) {
      (byCur[d.currency] ||= []).push(d);
    }
    const curs = CUR_ORDER.filter(x => byCur[x]);

    if (direction === 'expense') {
      // 借方明细在前：科目按金蝶编码类型(客户112202/供应商220202)，混合主体拆分行整行标记
      for (const d of details) {
        const r = rows.length + 1;
        const acct = acctOf(d.kingdee);
        rows.push(makeRow(r, m, d.abstract, acct.code, acct.name, true, d.amount, d.currency, 'txt', d.kingdee, d.split));
      }
      // 贷 12210302 按币种汇总在后
      for (const cur of curs) {
        const sum = Math.round(byCur[cur].reduce((a, b) => a + b.amount, 0) * 100) / 100;
        const r = rows.length + 1;
        rows.push(makeRow(r, m, `${DATA.period}${LABEL[company]}代付${cur}明细`, '12210302',
          '其他应收款_往来_BEST PARTNER LOGISTICS (HK) LIMITED', false, sum, cur, 'sum'));
      }
    } else {
      // 借 12210302 按币种汇总在前
      for (const cur of curs) {
        const sum = Math.round(byCur[cur].reduce((a, b) => a + b.amount, 0) * 100) / 100;
        const r = rows.length + 1;
        rows.push(makeRow(r, m, `${DATA.period}${LABEL[company]}代收${cur}明细`, '12210302',
          '其他应收款_往来_BEST PARTNER LOGISTICS (HK) LIMITED', true, sum, cur, 'sum'));
      }
      // 贷方明细在后：科目按金蝶编码类型(客户112202/供应商220202)，混合主体拆分行整行标记
      for (const d of details) {
        const r = rows.length + 1;
        const acct = acctOf(d.kingdee);
        rows.push(makeRow(r, m, d.abstract, acct.code, acct.name, false, d.amount, d.currency, 'txt', d.kingdee, d.split));
      }
    }
  }

  emit('expense');
  emit('income');

  const maxRow = rows.length;
  // 需人工调整的行数：所属公司主体涉及两个以上、按金额拆分到多家公司的流水
  const adjustCount = [...c.expense, ...c.income].filter(x => x.split).length;
  // 汇率填写面板：标题+说明各1行，表头第3行，币别数据第4-11行（8种）
  const panel = [];
  panel.push([{ v: `汇率填写面板 — ${DATA.period}`, style: 'ptitle' }, null, null]);
  panel.push([{ v: '请在黄色单元格手工填写本月汇率；借方/贷方金额 = 原币金额 × 汇率（保留两位小数）', style: 'pnote' }, null, null]);
  panel.push([{ v: '币别', style: 'th' }, { v: '汇率', style: 'th' }, { v: '备注', style: 'th' }]);
  ALL_CUR.forEach((cur, i) => {
    panel.push([{ v: cur, style: 'txt' }, { v: null, style: 'yrate', format: '0.0000' }, { v: '手工填写', style: 'pnote' }]);
  });
  panel.push([null, null, null]);
  panel.push([{ v: `共有 ${adjustCount} 行要调整`, style: 'warn' }, null,
    { v: '凭证列表中整行标红/橙底纹的行：所属公司主体涉及两个以上公司、已按金额拆分，请人工核对。', style: 'pnote' }]);
  panel.push([{ v: '说明：Sheet「凭证列表#2026年」日期列为文本 yyyy-mm-dd、黄色留空，凭证字/凭证号取流水凭证号“-”后数字，附件数默认 0。', style: 'pnote' }, null, null]);

  return {
    sheets: [
      {
        name: '凭证列表#2026年',
        rows,
        styles: {
          th:     { bold: true, fill: '#C0C0C0', color: '#000000', align: 'center', valign: 'center', wrap: true, border: 'thin' },
          ydate:  { fill: '#FFFF00', align: 'center' },
          txt:    { align: 'general', valign: 'center' },
          sum:    { align: 'general', valign: 'center', bold: true },
          money:  { format: '#,##0.00', align: 'right' },
          rate:   { format: '0.0000', align: 'right' },
          ptitle: { bold: true, size: 14, align: 'left' },
          pnote:  { align: 'left', wrap: true, color: '#595959' },
          yrate:  { fill: '#FFFF00', align: 'center' },
          // 混合主体拆分行：整行醒目底纹（浅橙红），提示需人工调整
          adj_ydate: { fill: '#FCE4D6', color: '#C00000', align: 'center' },
          adj_txt:   { fill: '#FCE4D6', color: '#C00000', align: 'general', valign: 'center' },
          adj_sum:   { fill: '#FCE4D6', color: '#C00000', align: 'general', valign: 'center', bold: true },
          adj_money: { fill: '#FCE4D6', color: '#C00000', format: '#,##0.00', align: 'right' },
          adj_rate:  { fill: '#FCE4D6', color: '#C00000', format: '0.0000', align: 'right' },
        },
        freeze: { rows: 1, cols: 0 },
        columns: {
          A: 13, B: 8, C: 8, D: 8, E: 9, F: 52, G: 11, H: 46,
          I: 14, J: 14, W: 15, X: 8, Y: 11,
        },
        styleRanges: [
          { range: `A1:Y1`, style: 'th' },
        ],
      },
      {
        name: '汇率填写面板',
        rows: panel,
        styles: {
          th:     { bold: true, fill: '#C0C0C0', align: 'center', border: 'thin' },
          txt:    { align: 'center' },
          yrate:  { fill: '#FFFF00', align: 'center' },
          ptitle: { bold: true, size: 14 },
          pnote:  { align: 'left', wrap: true, color: '#595959' },
          warn:   { bold: true, size: 12, color: '#C00000', fill: '#FCE4D6' },
        },
        columns: { A: 16, B: 14, C: 46 },
      },
    ],
    _meta: { company, detailRows: maxRow - 1 },
  };
}

for (const company of COMPANIES) {
  const spec = buildCompany(company);
  const meta = spec._meta;
  delete spec._meta;
  const safe = company;
  const path = join(OUT_DIR, `spec_${safe}.mjs`);
  writeFileSync(path, 'export default ' + JSON.stringify(spec, null, 2) + ';\n', 'utf8');
  console.log(company, '->', path, 'detailRows=', meta.detailRows);
}
