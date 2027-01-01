/**
 * measure-ui.mjs を、配って開いて測る流れごと確かめる（実ブラウザを使う）。
 *
 * ⚠️ わざと *.test.mjs という名前にしていない。配布先には `node --test` を引数なしで
 *    走らせるリポジトリがあり、そこでブラウザを起こすと CI が落ちる。
 *    ここを走らせるのは .github/workflows/measure-ci.yml（道具を直したときだけ）。
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const CLI = path.join(path.dirname(fileURLToPath(import.meta.url)), 'measure-ui.mjs');

function app(files) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'giga-measure-app-'));
  for (const [rel, body] of Object.entries(files)) {
    fs.mkdirSync(path.dirname(path.join(dir, rel)), { recursive: true });
    fs.writeFileSync(path.join(dir, rel), body);
  }
  return dir;
}

function measure(dir, args = []) {
  const out = path.join(dir, '.shots');
  const r = spawnSync(process.execPath, [CLI, '--out', out, ...args], { cwd: dir, encoding: 'utf8', timeout: 120000 });
  return { code: r.status, text: `${r.stdout}\n${r.stderr}`, out };
}

const page = (body, head = '') => `<!doctype html><html lang="ja"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">${head}
<style>body{margin:0;font:16px sans-serif;color:#000;background:#fff}</style></head><body>${body}</body></html>`;

test('崩れていない画面は 0 で終わり、3 つの大きさの画面写真が残る', () => {
  const dir = app({ 'index.html': page('<main><h1>かけざん</h1><button style="width:48px;height:48px">▶</button></main>') });
  try {
    const r = measure(dir);
    assert.equal(r.code, 0, r.text);
    for (const name of ['S', 'M', 'C']) assert.ok(fs.existsSync(path.join(r.out, `${name}.png`)), `${name}.png がありません`);
    assert.match(r.text, /見つかったものはありません/);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('小さいボタン・薄い文字・はみ出しは 1 で終わり、どれも名指しされる', () => {
  const dir = app({ 'index.html': page('<button id="go" style="width:30px;height:30px">GO</button><p style="color:#999">うすい</p><div id="wide" style="width:400px;height:10px"></div>') });
  try {
    const r = measure(dir);
    assert.equal(r.code, 1, r.text);
    assert.match(r.text, /タップ領域が小さい[\s\S]*#go/);
    assert.match(r.text, /文字が背景と見分けにくい[\s\S]*うすい/);
    assert.match(r.text, /横にはみ出している[\s\S]*#wide/);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('JS のエラーと、外の CDN を読もうとしたことは 1 で終わる（外がふさがれていても数える）', () => {
  const dir = app({ 'index.html': page('<h1>x</h1><script>throw new Error("boom-in-page")</script>', '<script src="https://cdn.jsdelivr.net/npm/not-real@1/x.js"></script>') });
  try {
    const r = measure(dir);
    assert.equal(r.code, 1, r.text);
    assert.match(r.text, /boom-in-page/);
    assert.match(r.text, /cdn\.jsdelivr\.net/);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('しきい値は quality.config.json の measure.tapMinPx に従う（44px のボタンは 44 なら合格、48 なら不合格）', () => {
  const body = page('<h1>x</h1><button style="width:44px;height:44px">▶</button>');
  const ok = app({ 'index.html': body });
  const strict = app({ 'index.html': body, 'quality.config.json': JSON.stringify({ measure: { tapMinPx: 48 } }) });
  try {
    assert.equal(measure(ok).code, 0);
    const r = measure(strict);
    assert.equal(r.code, 1, r.text);
    assert.match(r.text, /下限 48px: quality\.config\.json/);
  } finally {
    fs.rmSync(ok, { recursive: true, force: true });
    fs.rmSync(strict, { recursive: true, force: true });
  }
});

test('測れなかったときは 2 で終わる（何も描かれていない・押せない・GAS・開くページが無い）', () => {
  const blank = app({ 'index.html': '<!doctype html><html><body></body></html>' });
  const noClick = app({ 'index.html': page('<h1>x</h1>') });
  const gas = app({ 'index.html': page('<h1>x</h1>'), 'appsscript.json': '{}' });
  const nothing = app({ 'README.md': '# x' });
  try {
    for (const [dir, args, why] of [
      [blank, [], /何も描かれていません/],
      [noClick, ['--click', '#no-such-button'], /押せませんでした/],
      [gas, [], /Google Apps Script/],
      [nothing, [], /index\.html/],
    ]) {
      const r = measure(dir, args);
      assert.equal(r.code, 2, r.text);
      assert.match(r.text, why);
      assert.match(r.text, /合格ではありません/);
    }
  } finally {
    for (const d of [blank, noClick, gas, nothing]) fs.rmSync(d, { recursive: true, force: true });
  }
});

test('下へ送ると現れるところも測る（見えないまま飛ばして、合格にしない）', () => {
  const dir = app({ 'index.html': page(`<h1>x</h1><div style="height:3000px"></div><button id="later" style="width:20px;height:20px;opacity:0">x</button>
<script>new IntersectionObserver((seen) => { if (seen[0].isIntersecting) seen[0].target.style.opacity = 1; }).observe(document.getElementById('later'));</script>`) });
  try {
    const r = measure(dir);
    assert.equal(r.code, 1, r.text);
    assert.match(r.text, /#later/);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('--click で辿った先の画面を測る', () => {
  const dir = app({ 'index.html': page('<button id="open" style="width:48px;height:48px" onclick="document.getElementById(\'s2\').hidden=false;this.hidden=true">▶</button><section id="s2" hidden><button id="tiny" style="width:20px;height:20px">x</button></section>') });
  try {
    assert.equal(measure(dir).code, 0);
    const r = measure(dir, ['--click', '#open']);
    assert.equal(r.code, 1, r.text);
    assert.match(r.text, /#tiny/);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});
