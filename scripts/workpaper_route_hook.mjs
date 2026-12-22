#!/usr/bin/env node
/**
 * Cross-host prompt routing for the local workpaper toolchain.
 *
 * Codex:       node workpaper_route_hook.mjs codex
 *              UserPromptSubmit stdin -> hookSpecificOutput.additionalContext
 * Antigravity: node workpaper_route_hook.mjs antigravity
 *              PreInvocation stdin -> injectSteps
 *
 * The hook only adds a short route note for audit-workpaper fill/review
 * requests. It never edits files and never runs the toolchain itself. Any
 * parse or state error fails open so a broken hook cannot block a session.
 */

import { createHash } from 'node:crypto';
import { appendFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const ROUTE_TEXT = [
  '[本机审计底稿/函证/费用底稿路由] 本轮请求匹配审计底稿相关填写/复核。请优先走本机已安装的专用工具，不要自行用 openpyxl/pandas 重写填写或复核逻辑：',
  '请从 workpaper-quickfill 项目根目录运行。Python 用 `python`（宿主若用自带 Python，可替换为它的绝对路径）。',
  '- 只读查 Excel 模板登记：`python quickfill.py subjects --template "<模板.xlsx>"`',
  '- Excel 填写（subject/expense/cells）：`python quickfill.py fill --template "<模板.xlsx>" --data "<数据.xlsx>" --profile "<规则.json>" --out "<新交付.xlsx>" --dry-run --compact`；expense 的上期序时账可用 `--prior-data`；核对计划后去掉 `--dry-run` 正式填写。`fill` 会自动调用 workpaper-verifier 审核。',
  '- Word 模板批量生成：`python quickfill.py fill --template "<模板.docx>" --data "<清单.xlsx>" --out "<输出目录>" --profile "<规则.json>" --dry-run`；没有 profile 时先按 README 构造规则并保存，不能猜规则；核对后去掉 `--dry-run`。',
  '- 审核已有交付件：`python ../workpaper-verifier/audit_verify.py verify --delivered "<交付.xlsx>" --template "<原模板.xlsx>"`；刚由 fill 自动审核过的不要重复审。',
  '验收分级 `full-passed`=完整交付复验通过，其他状态不能直接交付。细节和失败处理见 audit-ops 技能与 `README.md`。结果同时看 assessment（clean/tied/notEvaluated）和审核 JSON，不只看退出码；不得覆盖原模板或客户文件。若本轮不是审计底稿/函证/费用底稿任务，请忽略本提示。',
].join('\n');

const EXPLICIT_ROUTE = /workpaper[-_ ]?quickfill|workpaper[-_ ]?verifier|quickfill\.py|audit_verify\.py|快速填写|快速审核|底稿填充/i;
const WORKPAPER = /审计底稿|工作底稿|底稿|work\s*paper/i;
const ACTION = /填|写|录入|生成|做|整理|审|核|查|看|验收|预演|交付|导出|改|修|校验|核对|比对|检查|fill|write|populate|generate|review|verify|audit|check|validate|deliver|dry[\s-]?run|preview|complete|update/i;
const AUDITISH = /审计|会计师|事务所|audit(?:ing)?|函证|询证函|确认函|confirmation|序时账|科目余额表|余额表|明细账|总账|审定表|会计凭证|记账凭证|试算平衡|销售费用|管理费用|财务费用|营业外|税金及附加|投资收益|研发费用|营业成本|营业收入/i;
const TEMPLATEISH = /模板|template|\.xlsx?\b|\.xlsm\b|\.docx?\b/i;

/**
 * A deliberately broad but task-shaped detector: either the tool name or
 * "workpaper/draft" plus an action. False positives are safe because the
 * injected note explicitly tells the model to ignore it for another task.
 *
 * @param {unknown} text
 * @returns {boolean}
 */
export function isWorkpaperTask(text) {
  if (typeof text !== 'string') return false;
  const s = text.trim();
  if (!s) return false;
  if (EXPLICIT_ROUTE.test(s)) return true;
  if (WORKPAPER.test(s) && ACTION.test(s)) return true;
  if (AUDITISH.test(s) && TEMPLATEISH.test(s) && ACTION.test(s)) return true;
  return false;
}

function textFromContent(content) {
  if (typeof content === 'string') return content;
  if (Array.isArray(content)) {
    return content
      .map((part) => {
        if (typeof part === 'string') return part;
        if (part && typeof part === 'object' && typeof part.text === 'string') return part.text;
        return '';
      })
      .filter(Boolean)
      .join('\n');
  }
  return '';
}

function unwrapUserRequest(text) {
  const request = /<USER_REQUEST>([\s\S]*?)<\/USER_REQUEST>/.exec(text);
  const body = request ? request[1] : text;
  return body.replace(/<ADDITIONAL_METADATA>[\s\S]*?<\/ADDITIONAL_METADATA>/g, '');
}

function latestUserTurnFromTranscript(rawPath) {
  if (!rawPath || typeof rawPath !== 'string') return '';
  let file = rawPath;
  if (file === '~' || file.startsWith('~/') || file.startsWith('~\\')) {
    file = join(homedir(), file.slice(1));
  }
  let content;
  try {
    content = readFileSync(file, 'utf8');
  } catch {
    return '';
  }
  let latest = '';
  for (const line of content.split(/\r?\n/)) {
    if (!line.trim()) continue;
    let event;
    try {
      event = JSON.parse(line);
    } catch {
      continue;
    }
    const role = event.role ?? event.message?.role ?? event.type;
    if (role !== 'user' && role !== 'USER_INPUT') continue;
    const value = event.content ?? event.text ?? event.message?.content ?? event.message?.text;
    const text = unwrapUserRequest(textFromContent(value)).trim();
    if (text) latest = text;
  }
  return latest;
}

function extractCodexPrompt(event) {
  const value = event.prompt ?? event.user_prompt;
  return typeof value === 'string' ? value : '';
}

function extractAntigravityPrompt(event) {
  if (typeof event.lastUserInput === 'string' && event.lastUserInput.trim()) {
    return event.lastUserInput;
  }
  return latestUserTurnFromTranscript(event.transcriptPath);
}

function stateDir() {
  return process.env.WORKPAPER_ROUTE_STATE_DIR || join(tmpdir(), 'workpaper-route-hook');
}

function antigravityStateFile(event) {
  const rawId = String(event.conversationId || event.rootConversationId || 'unknown');
  const safe = rawId.replace(/[^a-zA-Z0-9._-]/g, '_').slice(0, 80) || 'unknown';
  const digest = createHash('sha1').update(rawId).digest('hex').slice(0, 10);
  return join(stateDir(), `antigravity-${safe}-${digest}.json`);
}

function shouldInjectAntigravity(event, prompt) {
  const hash = createHash('sha256').update(prompt).digest('hex');
  const file = antigravityStateFile(event);
  let previous = '';
  try {
    previous = JSON.parse(readFileSync(file, 'utf8')).hash || '';
  } catch {
    // No state yet. Inject.
  }
  if (previous === hash) return false;
  try {
    mkdirSync(stateDir(), { recursive: true });
    writeFileSync(file, JSON.stringify({ hash, at: new Date().toISOString() }));
  } catch {
    // State is an optimisation only. On failure still inject.
  }
  return true;
}

function readStdin() {
  try {
    return readFileSync(0, 'utf8');
  } catch {
    return '';
  }
}

function traceRun(mode, event, output) {
  const file = process.env.WORKPAPER_ROUTE_TRACE_FILE;
  if (!file) return;
  try {
    mkdirSync(dirname(file), { recursive: true });
    appendFileSync(
      file,
      `${JSON.stringify({
        at: new Date().toISOString(),
        mode,
        sessionId: event.session_id || event.conversationId || event.rootConversationId || '',
        injected: Boolean(
          output?.hookSpecificOutput || (Array.isArray(output?.injectSteps) && output.injectSteps.length > 0),
        ),
      })}\n`,
    );
  } catch {
    // Tracing is diagnostic only.
  }
}

/**
 * @param {'codex'|'antigravity'} mode
 * @param {unknown} event
 * @returns {object}
 */
export function handleHook(mode, event) {
  if (!event || typeof event !== 'object' || Array.isArray(event)) return {};
  if (mode === 'codex') {
    const prompt = extractCodexPrompt(event);
    if (isWorkpaperTask(prompt)) {
      return {
        hookSpecificOutput: {
          hookEventName: 'UserPromptSubmit',
          additionalContext: ROUTE_TEXT,
        },
      };
    }
    return {};
  }
  if (mode === 'antigravity') {
    const prompt = extractAntigravityPrompt(event);
    if (isWorkpaperTask(prompt) && shouldInjectAntigravity(event, prompt)) {
      return { injectSteps: [{ systemMessage: { systemMessage: ROUTE_TEXT } }] };
    }
    return {};
  }
  return {};
}

function main() {
  const mode = process.argv[2];
  const raw = readStdin();
  let event = {};
  try {
    event = raw.trim() ? JSON.parse(raw) : {};
  } catch {
    event = {};
  }
  const output = handleHook(mode, event);
  traceRun(mode, event, output);
  process.stdout.write(JSON.stringify(output));
}

const invokedPath = process.argv[1] ? resolve(process.argv[1]) : '';
const thisPath = resolve(fileURLToPath(import.meta.url));
if (invokedPath === thisPath) {
  try {
    main();
  } catch {
    process.stdout.write('{}');
  }
}
