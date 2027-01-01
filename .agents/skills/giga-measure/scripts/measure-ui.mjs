#!/usr/bin/env node
/**
 * 【正本】standards/skills/giga-measure/scripts/measure-ui.mjs
 * 画面を実ブラウザで開いて測り、画面写真を撮る。配布先では
 * .claude/skills/giga-measure/scripts/measure-ui.mjs に置かれる（リポジトリ直下で走らせる）。
 *
 *   node .claude/skills/giga-measure/scripts/measure-ui.mjs
 *   node … --click "#start" --click ".mode-card"    押して辿った先の画面を測る
 *   node … --path /settings.html                     ほかのページを測る
 *   node … --root docs  --dark  --json  --out <dir>  --tap-min 48  --wait 500
 *
 * 測るもの（3 つの大きさ: 320×568・375×667・1366×768）:
 *   タップ領域の大きさ / 文字と背景のコントラスト（WCAG AA）/ 横へのはみ出し /
 *   JS のエラー / CSP 違反 / 宣言していない外部への通信（Zero-CDN）
 *
 * 終わり方: 0 見つかったもの無し / 1 直すものがある / 2 測れなかった（合格ではない）
 *
 * ⚠️ 静的な検査で見えないもの（rem で書いたボタンが狭い端末で下限を割る、
 *    半透明の面の上の文字が読めない、など）を、PR の前に自分で見つけるための道具。
 *    測ったあとは、画面写真を必ず開いて自分の目でも見ること（数字は見た目の代わりにならない）。
 */
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { scanPage } from './inpage.mjs';
import {
  VIEWPORTS, browserCandidates, declaredHosts, ignoredError, isGasApp, pickRoot, readConfig, resolveTapMin, summarize, undeclared,
} from './measure-lib.mjs';

const CSP_TEXT = /Content Security Policy|Refused to (load|execute|apply|connect|frame)/i;

function parseArgs(argv) {
  const out = { click: [], dark: false, json: false };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    const next = () => argv[++i];
    if (a === '--click') out.click.push(next());
    else if (a === '--path') out.path = next();
    else if (a === '--root') out.root = next();
    else if (a === '--out') out.out = next();
    else if (a === '--tap-min') out.tapMin = next();
    else if (a === '--wait') out.wait = Number(next()) || 0;
    else if (a === '--dark') out.dark = true;
    else if (a === '--json') out.json = true;
    else if (a === '--help' || a === '-h') out.help = true;
  }
  return out;
}

/** Playwright を探す。リポジトリに無くても、クラウドの環境には入っている */
function loadPlaywright() {
  for (const base of [import.meta.url, pathToFileURL(path.join(process.cwd(), 'noop.js')).href]) {
    try { return createRequire(base)('playwright'); } catch { /* 次を試す */ }
  }
  return null;
}

/** 配るフォルダを、外への口を開けずに配る（.. を含む要求は通さない） */
function serve(root) {
  const TYPES = {
    '.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.mjs': 'text/javascript',
    '.css': 'text/css', '.json': 'application/json', '.svg': 'image/svg+xml', '.png': 'image/png',
    '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif', '.webp': 'image/webp',
    '.ico': 'image/x-icon', '.woff2': 'font/woff2', '.woff': 'font/woff', '.webmanifest': 'application/manifest+json',
    '.mp3': 'audio/mpeg', '.wav': 'audio/wav', '.txt': 'text/plain; charset=utf-8',
  };
  const base = path.resolve(root);
  const server = http.createServer((req, res) => {
    let rel = decodeURIComponent((req.url || '/').split('?')[0]);
    if (rel.endsWith('/')) rel += 'index.html';
    const abs = path.join(base, path.normalize(rel).replace(/^(\.\.[/\\])+/, ''));
    if (!abs.startsWith(base)) { res.writeHead(403); res.end(); return; }
    fs.readFile(abs, (err, body) => {
      if (err) { res.writeHead(404); res.end('not found'); return; }
      /* 測るたびに作り直したものを読ませる（古い控えを測らない） */
      res.writeHead(200, { 'content-type': TYPES[path.extname(abs).toLowerCase()] || 'application/octet-stream', 'cache-control': 'no-store' });
      res.end(body);
    });
  });
  return new Promise((resolve) => server.listen(0, '127.0.0.1', () => resolve({ server, port: server.address().port })));
}

async function launch(chromium) {
  try { return await chromium.launch(); } catch (first) {
    for (const p of browserCandidates()) {
      try { return await chromium.launch({ executablePath: p }); } catch { /* 次を試す */ }
    }
    throw first;
  }
}

/**
 * いちど下まで送って、上へもどす（ページの中で動く）。
 *
 * 下へ送るとふわっと現れるところは、現れるまで透明なので、開いただけでは測れない。
 * ポータルのトップページは、押すところ 290 個のうち 36 個しか見ないまま
 * 「見つかったものはありません」と出していた（2027-01-01）。
 * 回数に上限があるのは、送るほど伸びるページで止まらなくなるのを防ぐため。
 */
async function showAll() {
  const drawn = () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done)));
  for (let i = 0; i < 300 && i * innerHeight * 0.8 < document.documentElement.scrollHeight; i++) {
    scrollTo({ top: i * innerHeight * 0.8, behavior: 'instant' });
    await drawn();
  }
  scrollTo({ top: 0, behavior: 'instant' });
}

async function measureOne(browser, view, { url, opts, config, tapMin, outDir }) {
  const context = await browser.newContext({ viewport: { width: view.width, height: view.height }, deviceScaleFactor: 1, colorScheme: view.colorScheme });
  await context.addInitScript(() => {
    window.__gigaCsp = [];
    document.addEventListener('securitypolicyviolation', (e) => window.__gigaCsp.push(`${e.violatedDirective}: ${e.blockedURI || '(inline)'}`));
  });
  const page = await context.newPage();
  const errors = new Set();
  const csp = new Set();
  const requested = [];
  page.on('console', (m) => {
    if (m.type() !== 'error') return;
    const text = m.text();
    if (CSP_TEXT.test(text)) csp.add(text.slice(0, 200));
    else if (!ignoredError(text, config)) errors.add(text.slice(0, 200));
  });
  page.on('pageerror', (e) => { if (!ignoredError(e.message, config)) errors.add(String(e.message).slice(0, 200)); });
  /* 外へ出ようとした要求はぜんぶ数える。手元では外がふさがれていて失敗することがあるが、
     出ようとしたこと自体が Zero-CDN の違反である */
  page.on('request', (r) => requested.push(r.url()));
  const result = { ...view, errors: [], csp: [], external: [] };
  try {
    await page.goto(url, { waitUntil: 'load', timeout: 20000 });
    await page.waitForLoadState('networkidle', { timeout: 5000 }).catch(() => {});
    await page.waitForTimeout(300 + (opts.wait || 0));
    for (const sel of opts.click) {
      try {
        await page.click(sel, { timeout: 5000 });
      } catch (e) {
        /* 辿れなかった画面を黙って飛ばさない（飛ばすと、測っていない画面が合格に見える） */
        result.notMeasured = `--click "${sel}" を押せませんでした（${String(e.message).split('\n')[0]}）`;
        return result;
      }
      await page.waitForLoadState('networkidle', { timeout: 5000 }).catch(() => {});
      await page.waitForTimeout(400);
    }
    await page.evaluate(showAll);
    await page.waitForTimeout(600);   // 現れきるのを待つ
    const shot = path.join(outDir, `${view.name}${view.colorScheme === 'dark' ? '-dark' : ''}.png`);
    await page.screenshot({ path: shot });
    result.screenshot = shot;
    result.scan = await page.evaluate(scanPage, { tapMinPx: tapMin.px });
    for (const c of await page.evaluate(() => window.__gigaCsp || [])) csp.add(c);
  } catch (e) {
    result.notMeasured = `画面を開けませんでした（${String(e.message).split('\n')[0]}）`;
  } finally {
    result.errors = [...errors];
    result.csp = [...csp];
    result.external = undeclared(requested, url, declaredHosts(config));
    await context.close();
  }
  return result;
}

async function main(argv) {
  const opts = parseArgs(argv);
  if (opts.help) {
    console.log(fs.readFileSync(fileURLToPath(import.meta.url), 'utf8').split('\n').slice(2, 20).map((l) => l.replace(/^ \* ?/, '')).join('\n'));
    return 0;
  }
  const repoDir = process.cwd();
  const config = readConfig(repoDir);
  const tapMin = resolveTapMin({ cli: opts.tapMin, config });
  const report = { repo: path.basename(repoDir), tapMin, config, viewports: [], notMeasured: [] };
  const finish = () => {
    const out = summarize(report);
    if (opts.json) console.log(JSON.stringify({ ...report, config: undefined, code: out.code }, null, 2));
    else for (const l of out.lines) console.log(l);
    return out.code;
  };

  let root = opts.root;
  if (!root) {
    if (isGasApp(repoDir)) {
      report.notMeasured.push('Google Apps Script のアプリは、手元では開けません（google.script.run が無い）。案内のページなどを測るなら --root で指定する');
      return finish();
    }
    const picked = pickRoot(repoDir);
    if (picked.error) { report.notMeasured.push(picked.error); return finish(); }
    root = picked.root;
    report.rootWhy = picked.why;
  }
  report.root = root;
  const pw = loadPlaywright();
  if (!pw) {
    report.notMeasured.push('Playwright が見つかりません。手元の端末なら npm i -D playwright と npx playwright install chromium のあとで走らせる（クラウドのセッションには入っている）');
    return finish();
  }
  const outDir = opts.out ? path.resolve(opts.out) : path.join(os.tmpdir(), 'giga-measure', `${report.repo}-${new Date().toISOString().replace(/[:.]/g, '-')}`);
  fs.mkdirSync(outDir, { recursive: true });
  const { server, port } = await serve(path.resolve(repoDir, root));
  let browser;
  try {
    try { browser = await launch(pw.chromium); } catch (e) {
      report.notMeasured.push(`ブラウザを起こせませんでした（${String(e.message).split('\n')[0]}）`);
      return finish();
    }
    const url = `http://127.0.0.1:${port}${opts.path ? (opts.path.startsWith('/') ? opts.path : `/${opts.path}`) : '/'}`;
    const schemes = opts.dark ? ['light', 'dark'] : ['light'];
    for (const colorScheme of schemes) {
      for (const view of VIEWPORTS) {
        const r = await measureOne(browser, { ...view, colorScheme }, { url, opts, config, tapMin, outDir });
        if (r.notMeasured) report.notMeasured.push(`${view.name}: ${r.notMeasured}`);
        report.viewports.push(r);
      }
    }
  } finally {
    if (browser) await browser.close();
    server.close();
  }
  return finish();
}

/* ポータルの .claude/skills/ は正本へのリンクで、import.meta.url はリンクの先（実体）を指す。
   打たれた道も実体まで辿ってから比べる。そろえないと、何も測らないまま exit 0 で終わる */
if (process.argv[1] && pathToFileURL(fs.realpathSync(process.argv[1])).href === import.meta.url) {
  main(process.argv.slice(2)).then((code) => process.exit(code))
    .catch((e) => { console.error(`⛔ 測れませんでした: ${e.stack ?? e.message}`); process.exit(2); });
}
export { main };
