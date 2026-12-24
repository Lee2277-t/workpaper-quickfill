#!/usr/bin/env node
/*
 * Thin adapter: read template/current/prior workbooks with the caller's
 * SheetJS build and the existing expense-core.js UMD module, then write a
 * plan JSON for the Python CLI. This script never writes an Excel workbook.
 *
 * Single mode: node expense_adapter.cjs --request request.json --plan plan.json
 * Batch mode:  node expense_adapter.cjs --batch-request reqs.json --batch-plan plans.json
 */

'use strict';

const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const { layouts, buildProfitPlan } = require('./profit_plan.cjs');

const MAX_CACHE_FILE_BYTES = 16 * 1024 * 1024;
const MAX_CACHE_TOTAL_BYTES = 48 * 1024 * 1024;

function parseArgs(argv) {
  const out = {};
  for (let i = 2; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === '--request' || arg === '--plan' || arg === '--batch-request' || arg === '--batch-plan') {
      out[arg.slice(2)] = argv[++i];
    } else {
      throw new Error('未知参数');
    }
  }
  const single = out.request && out.plan && !out['batch-request'] && !out['batch-plan'];
  const batch = out['batch-request'] && out['batch-plan'] && !out.request && !out.plan;
  if (!single && !batch) {
    throw new Error('请传 --request/--plan 或 --batch-request/--batch-plan');
  }
  return out;
}

function readJson(filePath) {
  return JSON.parse(fs.readFileSync(filePath, 'utf8').replace(/^\uFEFF/, ''));
}

function requireFile(filePath, label) {
  if (typeof filePath !== 'string' || !filePath) throw new Error(label + ' 路径为空');
  if (!fs.existsSync(filePath)) throw new Error(label + ' 不存在');
  return filePath;
}

// HD's adjustment formulas refer to fixed audit rows. Accept only the blank
// standard layout and check the actual planned writes, including reversals.
function checkSalesPlan(wb, plan, mapped, prior) {
  const audit = wb.Sheets['审定表'];
  const monthly = wb.Sheets['月度明细表'];
  if (!audit || !monthly || audit.B31?.v !== '合计' || monthly.B15?.v !== '合计' ||
      !String(monthly.B17?.v).includes('上年')) {
    throw new Error('HD 需要标准审定表和月度明细表，请检查合计行和上年行');
  }
  function requireBlank(sheet, columns, first, last) {
    for (let row = first; row <= last; row++) {
      for (const col of columns) {
        const cell = sheet[col + row];
        if (cell && (cell.f || (cell.v != null && cell.v !== ''))) {
          throw new Error('HD 仅支持金额及调整区空白的标准模板，请核对 ' + col + row);
        }
      }
    }
  }
  requireBlank(audit, 'CDEI', 7, 30);
  requireBlank(monthly, 'CDEFGHIJKLMN', 5, 14);
  requireBlank(monthly, 'CDEFGHIJKLMN', 17, 17);

  const amounts = new Map();
  for (const job of plan.jobs) {
    if (job.sheet !== '审定表' && job.sheet !== '月度明细表') continue;
    const isAudit = job.sheet === '审定表';
    for (const row of job.plan) {
      const label = row.cells.find(c => c.col === 1)?.value ||
        wb.Sheets[job.sheet]['B' + (row.row + 1)]?.v;
      for (const cell of row.cells) {
        if (cell.text) continue;
        const key = isAudit ? '审定:' + label : row.row === 16 ? '上年' : '月份:' + label;
        amounts.set(key + ':' + cell.col, Math.round(cell.value * 100));
      }
    }
  }
  function match(key, col, cents) {
    const id = key + ':' + col;
    if ((amounts.get(id) || 0) !== cents) {
      throw new Error('HD 实际计划与归集金额不符，请检查项目行容量、月份、跨月冲回和上年栏');
    }
    amounts.delete(id);
  }
  for (const label of mapped.labels) {
    const item = mapped.byLabel[label];
    match('审定:' + label, 2, item.curTotal);
    match('审定:' + label, 8, item.priorTotal);
    for (let m = 1; m <= 12; m++) match('月份:' + label, m + 1, item.curMonths[m]);
  }
  if (prior) {
    for (let m = 1; m <= 12; m++) match('上年', m + 1, prior.months[m]);
  }
  if (amounts.size) throw new Error('HD 计划中存在未核对的金额格');
  if (!plan.jobs.some(job => job.sheet === '审定表')) throw new Error('HD 无可写入的销售费用金额');
  plan.warnings.push('HD 月度明细表的调整列按固定行引用，后续录入调整前请逐项核对对应行。');
}

function createCaches() {
  return {
    modules: new Map(),
    journals: new Map(),
    journalBytes: 0,
    cacheHits: 0
  };
}

function executeRequest(request, caches) {
  const result = {
    ok: false,
    error: null,
    subjectCode: null,
    subjectName: null,
    auditSheet: null,
    monthlySheet: null,
    jobs: [],
    show: [],
    hide: [],
    previewCount: 0,
    cellCount: 0,
    warnings: [],
    checks: [],
    uncertainMappings: 0,
    current: null,
    prior: null
  };

  try {
    if (!request || typeof request !== 'object') throw new Error('request 必须是对象');
    const templatePath = requireFile(request.templatePath, '模板');
    const currentPath = requireFile(request.currentPath, '本期序时账');
    const expenseCorePath = path.resolve(requireFile(request.expenseCorePath, 'expense-core.js'));
    const xlsxPath = path.resolve(requireFile(request.xlsxPath, 'SheetJS (xlsx.full.min.js)'));

    const modKey = xlsxPath + '\0' + expenseCorePath;
    let mods = caches ? caches.modules.get(modKey) : null;
    if (!mods) {
      const XLSX = require(xlsxPath);
      const Exp = require(expenseCorePath);
      if (!XLSX || !XLSX.readFile || !XLSX.utils) {
        throw new Error('无法加载 SheetJS 模块');
      }
      if (!Exp || typeof Exp.identifyExpenseTemplate !== 'function') {
        throw new Error('无法加载 expense-core.js 模块');
      }
      mods = { XLSX, Exp };
      if (caches) caches.modules.set(modKey, mods);
    }
    const { XLSX, Exp } = mods;

    const readOptions = { cellFormula: true, cellStyles: false, cellNF: false };
    // Keep formulas without cached results visible during preflight.
    const templateWb = XLSX.read(fs.readFileSync(templatePath), {
      ...readOptions, type: 'buffer', sheetStubs: true
    });

    const identified = Exp.identifyExpenseTemplate(templateWb, XLSX);
    if (!identified) {
      throw new Error('未能识别为 HC/HD/HE/HF/HI/HJ/HK 等损益类底稿模板（按工作表名和标题判断）');
    }
    const expectedSubject = request.expectedSubject ? String(request.expectedSubject) : '';
    if (expectedSubject && identified !== expectedSubject) {
      throw new Error('模板识别科目 ' + identified + ' 与 profile.subject ' + expectedSubject + ' 不一致');
    }
    const subjectCode = identified;
    const subject = Exp.SUBJECTS[subjectCode];
    if (!subject) throw new Error('expense-core 不支持该损益科目');
    const sheetStubs = !!layouts[subjectCode];

    function readJournal(filePath, period) {
      const buf = fs.readFileSync(filePath);
      let cacheKey = null;
      if (caches && buf.length <= MAX_CACHE_FILE_BYTES) {
        const digest = crypto.createHash('sha256').update(buf).digest('hex');
        cacheKey = expenseCorePath + '\0' + xlsxPath + '\0' + digest + '\0' + (sheetStubs ? '1' : '0');
        const hit = caches.journals.get(cacheKey);
        if (hit) {
          caches.cacheHits += 1;
          return hit.picked;
        }
      }
      // The UMD SheetJS build's readFile needs set_fs in some Node setups;
      // reading bytes explicitly works across both its fs and web builds.
      const wb = XLSX.read(buf, { ...readOptions, type: 'buffer', sheetStubs });
      const picked = Exp.pickJournalSheet(wb, XLSX);
      if (!picked?.parsed) throw new Error(period + '序时账中未识别到序时账表头');
      picked.sheet = wb.Sheets[picked.name];
      picked.colLetter = XLSX.utils.encode_col;
      if (caches && cacheKey && caches.journalBytes + buf.length <= MAX_CACHE_TOTAL_BYTES) {
        caches.journals.set(cacheKey, { picked, bytes: buf.length });
        caches.journalBytes += buf.length;
      }
      return picked;
    }

    const pickedCurrent = readJournal(currentPath, '本期');
    const curRecords = pickedCurrent.parsed.records || [];

    let pickedPrior = null;
    let curAgg, priorAgg = null, plan;
    if (request.priorPath) {
      const priorPath = requireFile(request.priorPath, '上期序时账');
      pickedPrior = readJournal(priorPath, '上期');
    }

    const toc = request.toc && typeof request.toc === 'object' ? request.toc : {};
    const overrides = request.overrides && typeof request.overrides === 'object' ? request.overrides : {};
    if (layouts[subjectCode]) {
      plan = buildProfitPlan(templateWb, subject, pickedCurrent, pickedPrior, toc, overrides);
      curAgg = plan.cur;
      priorAgg = plan.prev;
      result.totals = plan.totals;
    } else {
      curAgg = Exp.aggregateByItem(curRecords, subjectCode);
      if (pickedPrior) priorAgg = Exp.aggregateByItem(pickedPrior.parsed.records, subjectCode);
      plan = Exp.buildExpenseWritePlan(templateWb, XLSX, subjectCode, curAgg, priorAgg, { toc, overrides });
    }
    if (!plan) throw new Error('expense-core 未返回写入计划');
    if (plan.error) throw new Error(String(plan.error));
    const jobs = Array.isArray(plan.jobs) ? plan.jobs : [];
    if (subjectCode === '6601' && !jobs.some(job => job.insertCount)) {
      const mapped = Exp.mapAggregatedItems(curAgg, priorAgg, subjectCode, overrides);
      checkSalesPlan(templateWb, plan, mapped, priorAgg);
    }
    if (!jobs.length) {
      result.error = '没有可写入的变更（本期/上期无该科目发生额，或与底稿现有值一致）';
      result.subjectCode = subjectCode;
      result.subjectName = plan.subjectName || subject.name;
      result.checks = (plan.checks || []).map(function (chk) {
        return { label: String(chk.label || ''), ok: !!chk.ok };
      });
      result.warnings = (plan.warnings || []).map(String);
      result.uncertainMappings = (plan.mapping || []).filter(function (row) {
        return row && row.confidence === 'low';
      }).length;
      return { exitCode: 1, plan: result };
    }

    let cellCount = 0;
    for (const job of jobs) {
      for (const row of (job.plan || [])) {
        cellCount += Array.isArray(row.cells) ? row.cells.length : 0;
      }
    }
    result.ok = true;
    result.subjectCode = subjectCode;
    result.subjectName = plan.subjectName || subject.name;
    result.auditSheet = plan.auditSheet || null;
    result.monthlySheet = plan.monthlySheet || null;
    result.jobs = jobs;
    result.show = Array.isArray(plan.show) ? plan.show : [];
    result.hide = Array.isArray(plan.hide) ? plan.hide : [];
    result.previewCount = Array.isArray(plan.preview) ? plan.preview.length : cellCount;
    result.cellCount = cellCount;
    result.skippedZeroTargets = Array.isArray(plan.skippedZeroTargets) ? plan.skippedZeroTargets : [];
    if (result.skippedZeroTargets.length) {
      result.skippedZeroAmounts = result.skippedZeroTargets.length;
    }
    result.warnings = (plan.warnings || []).map(String);
    result.checks = (plan.checks || []).map(function (chk) {
      return { label: String(chk.label || ''), ok: !!chk.ok };
    });
    result.uncertainMappings = (plan.mapping || []).filter(function (row) {
      return row && row.confidence === 'low';
    }).length;
    result.current = {
      sheet: pickedCurrent.name,
      records: curRecords.length,
      closingSkipped: curAgg && curAgg.closingSkipped ? curAgg.closingSkipped : 0
    };
    result.prior = pickedPrior ? {
      sheet: pickedPrior.name,
      records: (pickedPrior.parsed.records || []).length,
      closingSkipped: priorAgg && priorAgg.closingSkipped ? priorAgg.closingSkipped : 0
    } : null;
    return { exitCode: 0, plan: result };
  } catch (err) {
    result.ok = false;
    result.error = err && err.message ? String(err.message) : '适配器执行失败';
    return { exitCode: 1, plan: result };
  }
}

function run() {
  const args = parseArgs(process.argv);
  if (args['batch-request']) {
    const batchReq = readJson(args['batch-request']);
    const requests = Array.isArray(batchReq) ? batchReq : batchReq?.requests;
    if (!Array.isArray(requests)) {
      throw new Error('batch-request 必须是数组或含 requests 数组的对象');
    }
    const caches = createCaches();
    const results = requests.map(function (req) {
      const outcome = executeRequest(req, caches);
      return { ok: outcome.exitCode === 0 && outcome.plan.ok === true, exitCode: outcome.exitCode, plan: outcome.plan };
    });
    fs.writeFileSync(args['batch-plan'], JSON.stringify({
      ok: true,
      cacheHits: caches.cacheHits,
      results
    }), 'utf8');
    return 0;
  }

  const request = readJson(args.request);
  const outcome = executeRequest(request, null);
  fs.writeFileSync(args.plan, JSON.stringify(outcome.plan), 'utf8');
  return outcome.exitCode;
}

let code = 1;
try {
  code = run();
} catch (err) {
  try {
    process.stderr.write(
      'expense_adapter: ' +
        (err && err.message ? String(err.message) : '适配器启动失败') +
        '\n'
    );
  } catch (ignored) {}
  code = 1;
}
process.exit(code);
