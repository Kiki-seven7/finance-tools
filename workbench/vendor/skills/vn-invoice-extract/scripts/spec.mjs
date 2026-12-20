// 越南发票抓取结果 —— 工作簿 spec（由 buildxlsx.mjs 消费）
// 数据来源：环境变量 VN_DISPLAY_ROWS 指向 display_rows.json
import { readFileSync } from 'node:fs';

const DATA_PATH = process.env.VN_DISPLAY_ROWS;
if (!DATA_PATH) throw new Error('缺少环境变量 VN_DISPLAY_ROWS（指向 display_rows.json）');
const data = JSON.parse(readFileSync(DATA_PATH, 'utf8'));

// 明细表行标记 -> 样式族（整行统一着色）
const STYLE = {
  normal:   { td: 'td',    seq: 'seq',    money: 'money',      c: 'seq' },
  mismatch: { td: 'warn',  seq: 'warn_c', money: 'warn_money', c: 'warn_c' },
  multi:    { td: 'multi', seq: 'multi_c', money: 'multi_money', c: 'multi_c' },
};
const S = (mark, kind) => STYLE[mark][kind];

// 汇总表行标记 -> 样式族（仅金额不一致整行标红，其余不标色）
const S_SUM = (mark, kind) => {
  const map = mark === 'mismatch'
    ? { td: 'warn', seq: 'warn_c', money: 'warn_money', c: 'warn_c' }
    : { td: 'td', seq: 'seq', money: 'money', c: 'seq' };
  return map[kind];
};

// ---------- Sheet1：越南发票汇总（按银行流水一行；发票号同格分行） ----------
const summaryRows = [data.summaryHeaders.map(h => ({ v: h, style: 'th' }))];
for (const r of data.summaryRows) {
  const mk = (v, kind = 'td') => ({ v: v ?? null, style: S_SUM(r.mark, kind) });
  const money = v => ({ v: v ?? null, style: S_SUM(r.mark, 'money') });
  const invoiceNos = r.invoiceNos.join('\n'); // 同格换行
  summaryRows.push([
    mk(r.seq, 'seq'),
    mk(r.folder),
    mk(invoiceNos),
    mk(r.sellerTax),
    mk(r.seller),
    money(r.net),
    money(r.vat),
    money(r.gross),
    mk(r.remark),
  ]);
}

// ---------- Sheet2：越南发票抓取明细（每张正式发票一行，无备注列） ----------
const detailRows = [data.detailHeaders.map(h => ({ v: h, style: 'th' }))];
for (const r of data.detailRows) {
  const mk = (v, kind = 'td') => ({ v: v ?? null, style: S(r.mark, kind) });
  const money = v => ({ v: v ?? null, style: S(r.mark, 'money') });
  detailRows.push([
    mk(r.seq, 'seq'),
    mk(r.buyer),
    mk(r.buyerTax),
    mk(r.seller),
    mk(r.sellerTax),
    mk(r.invoiceNo),
    { d: r.date, style: S(r.mark, 'td'), format: 'yyyy-mm-dd' },
    money(r.net),
    money(r.vat),
    money(r.gross),
    mk(r.folder),
    mk(r.mismatch ? '是' : '', 'c'),
  ]);
}

const lastSummaryRow = summaryRows.length;
const lastDetailRow = detailRows.length;

const TH = { bold: true, fill: '#4472C4', color: '#FFFFFF', align: 'center', valign: 'center', wrap: true, border: 'thin' };
const WARN = { fill: '#FFC7CE', color: '#9C0006' };
const MULTI = { fill: '#FFEB9C', color: '#9C6500' };

export default {
  sheets: [
    {
      name: '越南发票汇总',
      rows: summaryRows,
      styles: {
        th: TH,
        td: { align: 'left', valign: 'center', wrap: true, border: 'thin' },
        seq: { align: 'center', valign: 'center', border: 'thin' },
        money: { format: '#,##0', align: 'right', valign: 'center', border: 'thin' },
        // 金额不一致：整行红（其余情况一律不标色）
        warn: { ...WARN, align: 'left', valign: 'center', wrap: true, border: 'thin' },
        warn_c: { ...WARN, bold: true, align: 'center', valign: 'center', border: 'thin' },
        warn_money: { ...WARN, align: 'right', valign: 'center', border: 'thin', format: '#,##0' },
      },
      freeze: { rows: 1, cols: 1 },
      filter: `A1:I${lastSummaryRow}`,
      columns: { A: 6, B: 44, C: 24, D: 15, E: 84, F: 17, G: 13, H: 17, I: 18 },
      rowHeights: data.summaryRowHeights,
    },
    {
      name: '越南发票抓取明细',
      rows: detailRows,
      styles: {
        th: TH,
        td: { align: 'left', valign: 'center', border: 'thin' },
        seq: { align: 'center', valign: 'center', border: 'thin' },
        money: { format: '#,##0', align: 'right', valign: 'center', border: 'thin' },
        // 金额不一致：整行红
        warn: { ...WARN, align: 'left', valign: 'center', border: 'thin' },
        warn_c: { ...WARN, bold: true, align: 'center', valign: 'center', border: 'thin' },
        warn_money: { ...WARN, align: 'right', valign: 'center', border: 'thin', format: '#,##0' },
        // 多张正式发票：整行黄橙
        multi: { ...MULTI, align: 'left', valign: 'center', border: 'thin' },
        multi_c: { ...MULTI, bold: true, align: 'center', valign: 'center', border: 'thin' },
        multi_money: { ...MULTI, align: 'right', valign: 'center', border: 'thin', format: '#,##0' },
      },
      freeze: { rows: 1, cols: 1 },
      filter: `A1:L${lastDetailRow}`,
      columns: {
        A: 6, B: 44, C: 15, D: 40, E: 15, F: 20, G: 13,
        H: 17, I: 13, J: 17, K: 44, L: 15,
      },
    },
  ],
};
