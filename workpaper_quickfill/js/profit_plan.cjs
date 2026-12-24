'use strict';

// Standard blank layouts only. Coordinates here are one-based, unlike excel_batch.
const layouts = {
  '6403': { current: 'C', prior: 'H', total: 16, slots: [14, 15] },
  '6603': { current: 'C', prior: 'H', total: 12 },
  '6111': { current: 'D', prior: 'J', total: 13, slots: [8, 9, 10, 11], credit: true },
  '6301': { current: 'D', prior: 'I', total: 14, monthlyTotal: 19, credit: true },
  '6711': { current: 'D', prior: 'I', total: 13, monthlyTotal: 16 },
};
const aliases = {
  '6403': { 城建税: '城市维护建设税', 地方教育费附加: '地方教育附加' },
  '6603': { 利息费用: '利息支出', 利息收入: '减：利息收入', 汇兑收益: '减：汇兑收益', 手续费: '银行手续费' },
  '6111': { 权益法: '权益法核算的长期股权投资收益', 成本法: '成本法核算的长期股权投资收益' },
};
const financeColumns = ['C', 'D', 'F', 'G', 'I', 'J'];
const months = 'BCDEFGHIJKLM';

function cents(value, where) {
  if (value == null || value === '') return 0;
  const text = String(value).trim();
  if (!/^-?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d{1,2})?$/.test(text)) {
    throw new Error(where + '金额无法精确到分，请检查原始借贷列');
  }
  const [whole, fraction = ''] = text.replace(/,/g, '').split('.');
  const amount = Number(whole + fraction.padEnd(2, '0'));
  if (Math.abs(amount) >= 1e15) throw new Error(where + '金额超出 Excel 可靠精度');
  return amount;
}

function buildProfitPlan(wb, subject, current, prior, toc, overrides) {
  const code = subject.code;
  const spec = layouts[code];
  const finance = code === '6603';
  const auditSheet = subject.auditSheet, monthlySheet = subject.monthlySheet;
  const audit = wb.Sheets[auditSheet], monthly = wb.Sheets[monthlySheet];
  if (audit?.B1?.v !== subject.name + '审定表' || audit['B' + spec.total]?.v !== '合计' ||
      (monthlySheet && !monthly)) throw new Error('缺少标准审定表、合计行或月明细表');
  const fields = { company: 'C2', periodEnd: 'F3', preparer: 'C4', reviewer: 'F4',
                   preparedDate: 'C5', reviewedDate: 'F5' };
  const writes = new Map(), totals = [], skippedZeroTargets = [];
  function colIndex(addr) {
    const letters = /^([A-Z]+)/.exec(addr)[1];
    let n = 0;
    for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n;
  }
  function blank(sheet, addr) {
    const cell = wb.Sheets[sheet]?.[addr];
    if (cell?.f || (cell?.v != null && cell.v !== '')) {
      throw new Error(sheet + '!' + addr + ' 已有内容或公式，请使用未调整的空白模板');
    }
  }
  function put(sheet, addr, value, previous) {
    if (value === 0) {
      skippedZeroTargets.push([sheet, Number(addr.replace(/^[A-Z]+/, '')), colIndex(addr)]);
      return;
    }
    const text = typeof value === 'string';
    if (!text && (!Number.isSafeInteger(value) || Math.abs(value) >= 1e15)) throw new Error('汇总金额超出安全精度');
    if (previous == null) blank(sheet, addr);
    const row = Number(addr.slice(1)) - 1, col = addr.charCodeAt(0) - 65;
    if (!writes.has(sheet)) writes.set(sheet, new Map());
    const rows = writes.get(sheet);
    if (!rows.has(row)) rows.set(row, []);
    rows.get(row).push({ col, value: text ? value : value / 100, text, previous });
  }
  function checkTotal(sheet, addr, amount) {
    if (!wb.Sheets[sheet][addr]?.f) throw new Error(sheet + '!' + addr + ' 缺少合计公式');
    totals.push({ sheet, addr, cents: amount });
  }
  if (!wb.Sheets['目录'] && Object.values(toc).some(Boolean)) throw new Error('模板缺少目录，无法写入登记信息');
  if (wb.Sheets['目录']) {
    for (const [field, addr] of Object.entries(fields)) {
      if (toc[field] && wb.Sheets['目录'][addr]?.v !== toc[field]) put('目录', addr, toc[field]);
    }
  }
  const header = code === '6403' ? 4 : 5;
  if (!String(audit[spec.current + header]?.v).includes('未审数') ||
      !String(audit[spec.prior + header]?.v).includes('审定数')) {
    throw new Error('审定表本期未审或上期审定列不匹配');
  }
  const targets = new Map(), slots = [];
  for (let row = 6; row < spec.total; row++) {
    const cell = audit['B' + row];
    const label = String(cell?.v ?? '').trim();
    if (spec.slots?.includes(row) && !cell?.f && (!label || /^…+$/.test(label))) {
      slots.push(row);
    } else if (label) {
      if (targets.has(label)) throw new Error('审定表项目重复，请核对 B 列');
      targets.set(label, row);
    }
    for (const col of spec.current === 'C' ? 'CDEH' : 'DEF' + spec.prior) blank(auditSheet, col + row);
  }
  if (finance) {
    for (const col of ['C', 'H']) {
      const formula = String(audit[col + '12']?.f).replace(/[\s$]/g, '').toUpperCase();
      if (formula !== `ROUND(${col}6-${col}7+${col}8-${col}9+SUM(${col}10:${col}11),2)`) {
        throw new Error('HF 合计公式与减项布局不一致');
      }
    }
    financeColumns.forEach((col, i) => {
      const label = subject.standardLabels[i];
      if (targets.get(label) !== i + 6 || monthly[col + '4']?.v !== label.replace(/^减：/, '')) {
        throw new Error('HF 审定表与月表项目顺序不符');
      }
      for (let r = 6; r <= 19; r++) if (r !== 18) blank(monthlySheet, col + r);
    });
    if (monthly.A18?.v !== '合计' || monthly.A19?.v !== '上期数') throw new Error('HF 月表缺少合计或上期行');
  }
  const bottom = spec.monthlyTotal;
  if (bottom) {
    if (monthly['A' + bottom]?.v !== '合计' || !String(monthly['A' + (bottom + 2)]?.v).startsWith('上年')) {
      throw new Error('月表合计或上年行不匹配');
    }
    for (let r = 6; r < bottom; r++) {
      for (const col of 'A' + months + 'O') blank(monthlySheet, col + r);
    }
    for (const col of months + 'O') blank(monthlySheet, col + (bottom + 2));
  }
  if (monthlySheet) {
    for (let m = 1; m <= 12; m++) {
      if (monthly[finance ? 'A' + (5 + m) : months[m - 1] + '5']?.v !== m + '月') {
        throw new Error('月明细表月份不完整或顺序不符');
      }
    }
  }

  // Named mappings only. Never infer an income/expense category from a substring.
  const items = new Map();
  function collect(source, period) {
    const journal = { total: 0, months: Array(13).fill(0), closingSkipped: 0 };
    if (!source) return journal;
    const { debit, credit, month } = source.layout.cols;
    const year = /^(\d{4})[年/.-]/.exec(toc.periodEnd || '')?.[1];
    for (const rec of source.parsed.records) {
      if (!rec.code.startsWith(code)) continue;
      const where = (period ? '上期' : '本期') + '序时账第 ' + (rec.rowIndex + 1) + ' 行';
      if (year && rec.year && rec.year !== Number(year) - period) {
        throw new Error(where + '年份与指定期间不一致');
      }
      if (rec.isClosing) {
        if (!/^(?:期末|月末|年末)?结转(?:本期|本月|本年)?(?:损益|利润)$/.test(rec.summary)) {
          throw new Error(where + '含不明确的结转摘要，请先核实范围');
        }
        journal.closingSkipped++;
        continue;
      }
      const row = source.grid.rows[rec.rowIndex];
      for (const col of [debit, credit]) {
        const cell = source.sheet[source.colLetter(col) + (rec.rowIndex + 1)];
        if (cell?.t === 'e' || (cell?.f && cell.v == null)) throw new Error(where + '借贷列包含错误或未重算公式');
      }
      if (row[debit] == null && row[credit] == null) throw new Error(where + '缺少借贷金额');
      const net = (cents(row[debit], where) - cents(row[credit], where)) * (spec.credit ? -1 : 1);
      if (!net) continue;
      if (monthlySheet && (!(rec.month >= 1 && rec.month <= 12) ||
          (month >= 0 && row[month] != null && !/^0?([1-9]|1[0-2])月?$/.test(String(row[month]).trim())))) {
        throw new Error(where + '缺少有效月份');
      }
      const override = overrides[code + '|' + rec.item + '|'];
      const label = override || aliases[code]?.[rec.item] || rec.item;
      if (!label || (!override && !subject.standardLabels.includes(label)) ||
          (!override && code === '6711' && /罚款|滞纳金|违约金|罚金/.test(rec.summary))) {
        throw new Error(where + '项目归属待确认，请在 profile.overrides 指定审定表项目');
      }
      if (!targets.has(label)) {
        if (!slots.length || !subject.standardLabels.includes(label)) throw new Error(where + '无匹配项目或预留行已满');
        const r = slots.shift();
        targets.set(label, r);
        put(auditSheet, 'B' + r, label, audit['B' + r]?.v || undefined);
      }
      if (!items.has(label)) items.set(label, { totals: [0, 0], months: Array(13).fill(0) });
      const item = items.get(label);
      item.totals[period] += net;
      if (!period) item.months[rec.month] += net;
      journal.total += net;
      journal.months[rec.month] += net;
    }
    return journal;
  }
  const cur = collect(current, 0), prev = collect(prior, 1);
  const active = Array.from(items.values()).some(item =>
    item.totals.some(Boolean) || (monthlySheet && item.months.some(Boolean)));
  if (!active) throw new Error('没有可填写的科目发生额');
  let detail = 6;
  for (const [label, item] of items) {
    const r = targets.get(label);
    // The template subtracts income. Negate the signed net, including reversals.
    const sign = finance && (r === 7 || r === 9) ? -1 : 1;
    const adjusted = spec.current === 'C' ? 'F' : 'G';
    if (item.totals[0]) checkTotal(auditSheet, adjusted + r, sign * item.totals[0]);
    put(auditSheet, spec.current + r, sign * item.totals[0]);
    put(auditSheet, spec.prior + r, sign * item.totals[1]);
    if (finance) {
      const col = financeColumns[r - 6];
      for (let m = 1; m <= 12; m++) put(monthlySheet, col + (m + 5), sign * item.months[m]);
      put(monthlySheet, col + '19', sign * item.totals[1]);
    }
    if (bottom && item.months.some(Boolean)) {
      if (detail >= bottom) throw new Error('月表可用项目行不足');
      put(monthlySheet, 'A' + detail, label);
      for (let m = 1; m <= 12; m++) put(monthlySheet, months[m - 1] + detail, item.months[m]);
      detail++;
    }
  }
  if (bottom) {
    for (let m = 1; m <= 12; m++) put(monthlySheet, months[m - 1] + (bottom + 2), prev.months[m]);
  }
  checkTotal(auditSheet, spec.current + spec.total, cur.total);
  checkTotal(auditSheet, (spec.current === 'C' ? 'F' : 'G') + spec.total, cur.total);
  checkTotal(auditSheet, spec.prior + spec.total, prev.total);
  if (monthlySheet) {
    for (let m = 1; m <= 12; m++) {
      checkTotal(monthlySheet, finance ? 'B' + (m + 5) : months[m - 1] + bottom, cur.months[m]);
    }
    checkTotal(monthlySheet, finance ? 'B18' : 'N' + bottom, cur.total);
    checkTotal(monthlySheet, finance ? 'B19' : 'N' + (bottom + 2), prev.total);
  }
  const jobs = Array.from(writes, ([sheet, rows]) => ({
    sheet, plan: Array.from(rows, ([row, cells]) => ({ row, cells }))
  }));
  const checks = (prior ? [cur, prev] : [cur]).map((journal, i) => ({
    label: (i ? '上期' : '本期') + '净额核对',
    ok: Array.from(items.values()).reduce((sum, item) => sum + item.totals[i], 0) === journal.total
  }));
  return { auditSheet, monthlySheet, jobs, totals, checks, cur, prev,
           skippedZeroTargets,
           show: ['目录', auditSheet, monthlySheet].filter(name => wb.Sheets[name]) };
}

module.exports = { layouts, buildProfitPlan };
