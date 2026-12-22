import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { isWorkpaperTask } from '../scripts/workpaper_route_hook.mjs';

const HERE = dirname(fileURLToPath(import.meta.url));
const SCRIPT = resolve(HERE, '../scripts/workpaper_route_hook.mjs');

function runHook(mode, payload, stateDir, extraEnv = {}) {
  const env = { ...process.env, ...extraEnv };
  if (stateDir) env.WORKPAPER_ROUTE_STATE_DIR = stateDir;
  return spawnSync(process.execPath, [SCRIPT, mode], {
    input: typeof payload === 'string' ? payload : JSON.stringify(payload),
    encoding: 'utf8',
    env,
    timeout: 15000,
    windowsHide: true,
  });
}

function withState(t) {
  const dir = mkdtempSync(join(tmpdir(), 'wqf-route-hook-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  return dir;
}

test('detects audit workpaper, confirmation and expense prompts in Chinese and English', () => {
  const positives = [
    '请帮我填一下这份审计底稿，模板是 ET 固定资产清理。',
    '复核这份交付底稿，看看公式有没有丢。',
    'Use workpaper-quickfill to fill the template.',
    '快速审核一下 D:\\Temp\\x.xlsx',
    '这个审计模板能自动填吗？',
    'Please verify the delivered audit workpaper against the original.',
    '请用这份审计函证 Word 模板和清单批量生成函证文件，先预演。',
    '根据 2026 年序时账填一下这份 HE 管理费用模板，先看计划。',
  ];
  for (const prompt of positives) assert.equal(isWorkpaperTask(prompt), true, prompt);

  const negatives = [
    '帮我写一个 Python 爬虫',
    '今天天气怎么样',
    '请审核一下这份合同',
    'Fill this PDF form',
    '审查一下这个 JavaScript 函数',
    '帮我做一个 Word 会议通知模板',
    '请翻译一份 Word 模板',
    '',
  ];
  for (const prompt of negatives) assert.equal(isWorkpaperTask(prompt), false, prompt);
});

test('Codex hook injects context for a matching prompt and stays silent otherwise', () => {
  const state = withState(test);
  const payload = {
    prompt: '请帮我填一下这份审计底稿，先只读看看模板。',
    cwd: 'D:\\Projects',
    session_id: 'codex-test-1',
  };
  const hit = runHook('codex', payload, state);
  assert.equal(hit.status, 0, hit.stderr);
  const json = JSON.parse(hit.stdout);
  assert.equal(json.hookSpecificOutput.hookEventName, 'UserPromptSubmit');
  const context = json.hookSpecificOutput.additionalContext;
  assert.match(context, /workpaper-quickfill/);
  assert.match(context, /--compact/);
  assert.match(context, /audit_verify\.py/);
  assert.match(context, /Word/);
  assert.match(context, /expense|管理费用|序时账/);
  assert.match(context, /非审计底稿任务|不是审计底稿/);

  const miss = runHook('codex', { ...payload, prompt: '今天天气怎么样' }, state);
  assert.equal(miss.status, 0);
  assert.deepEqual(JSON.parse(miss.stdout), {});
});

test('routes Word and expense prompts and leaves generic Word templates alone', () => {
  const state = withState(test);
  const prompts = [
    '请用这份审计函证 Word 模板和清单批量生成函证文件，先预演。',
    '根据 2026 年序时账填一下这份 HE 管理费用模板，先看计划。',
  ];
  for (const prompt of prompts) {
    const result = runHook(
      'codex',
      { prompt, cwd: 'D:\\Projects', session_id: 'codex-route-branch-test' },
      state,
    );
    assert.equal(result.status, 0, result.stderr);
    const context = JSON.parse(result.stdout).hookSpecificOutput.additionalContext;
    assert.match(context, /workpaper-quickfill/);
    assert.match(context, /Word/);
    assert.match(context, /expense|管理费用|序时账/);
  }

  const ignored = runHook(
    'codex',
    {
      prompt: '帮我做一个 Word 会议通知模板',
      cwd: 'D:\\Projects',
      session_id: 'codex-route-branch-test',
    },
    state,
  );
  assert.equal(ignored.status, 0, ignored.stderr);
  assert.deepEqual(JSON.parse(ignored.stdout), {});
});

test('Codex hook fails open on malformed input', () => {
  const result = runHook('codex', '{not json', withState(test));
  assert.equal(result.status, 0);
  assert.deepEqual(JSON.parse(result.stdout), {});
});

test('Antigravity hook injects once per prompt and handles new prompts', (t) => {
  const state = withState(t);
  const payload = {
    conversationId: 'conv-workpaper-test',
    workspacePaths: ['D:\\Projects'],
    lastUserInput: '帮我复核这份交付底稿，先不要改文件。',
  };
  const first = runHook('antigravity', payload, state);
  assert.equal(first.status, 0, first.stderr);
  const firstJson = JSON.parse(first.stdout);
  const injected = firstJson.injectSteps?.[0]?.systemMessage?.systemMessage || '';
  assert.match(injected, /workpaper-quickfill/);
  assert.match(injected, /audit_verify\.py/);

  const duplicate = runHook('antigravity', payload, state);
  assert.equal(duplicate.status, 0);
  assert.deepEqual(JSON.parse(duplicate.stdout), {});

  const different = runHook(
    'antigravity',
    { ...payload, lastUserInput: '请查一下这份底稿的模板里哪些格能填。' },
    state,
  );
  assert.equal(different.status, 0);
  assert.match(JSON.parse(different.stdout).injectSteps?.[0]?.systemMessage?.systemMessage || '', /subjects/);

  const unrelated = runHook('antigravity', { ...payload, lastUserInput: '写个排序算法' }, state);
  assert.equal(unrelated.status, 0);
  assert.deepEqual(JSON.parse(unrelated.stdout), {});
});

test('Antigravity fallback reads the latest user prompt from the transcript', (t) => {
  const state = withState(t);
  const dir = mkdtempSync(join(tmpdir(), 'wqf-route-transcript-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const transcriptPath = join(dir, 'transcript.jsonl');
  writeFileSync(
    transcriptPath,
    [
      JSON.stringify({ role: 'assistant', content: '先前的回答' }),
      JSON.stringify({ role: 'user', content: '旧问题' }),
      JSON.stringify({ role: 'assistant', content: '...' }),
      JSON.stringify({
        role: 'user',
        content: '<ADDITIONAL_METADATA>ignored</ADDITIONAL_METADATA>\n<USER_REQUEST>请帮我审核这份交付底稿。</USER_REQUEST>',
      }),
    ].join('\n'),
  );
  const payload = { conversationId: 'conv-transcript-test', workspacePaths: ['D:\\Projects'], transcriptPath };
  const result = runHook('antigravity', payload, state);
  assert.equal(result.status, 0, result.stderr);
  assert.match(JSON.parse(result.stdout).injectSteps?.[0]?.systemMessage?.systemMessage || '', /audit_verify\.py/);
});
