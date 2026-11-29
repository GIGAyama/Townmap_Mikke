/**
 * 【正本】standards/skills/giga-measure/scripts/measure-lib.mjs
 * 画面の実測（measure-ui.mjs）の、ブラウザを使わない部分。テストから直に呼ぶ。
 *
 * ── なぜ正本にしたか（2026-11-29）──────────────────────────
 *
 * 10 本のリポジトリに、それぞれ手書きの「実ブラウザで測る」道具があった
 * （200〜480 行。中身はほぼ同じ: タップ領域・コントラスト・横スクロール・JS のエラー）。
 * 細かいところが食い違っていて、2 本には生きた不具合があった。
 *   ・8 本が、canvas で読んだ色を透明度で割っていた。半透明の面が明るく読まれ、
 *     3.19 しかないものが 4.45 と出ていた（コントラストが足りないのに合格）
 *   ・1 本は、SW の版を決め打ちの文字列で書きかえていて、更新の検査が一度も働かない
 * 残りの 34 本には、道具そのものが無かった。
 */
import fs from 'node:fs';
import path from 'node:path';

/**
 * タップ領域の下限の既定値。GIGA Standard v5 §7 の実測で、艦隊の 10 本が使っている値。
 * ⚠️ ルールの既定（新しく作るアプリは 48px）とは違う。既存のアプリはこの値で作られて
 *    いて、ルールも「既存のものはそのリポジトリのゲートに従う」としている。
 *    新しく作るアプリは quality.config.json の measure.tapMinPx に 48 を書く。
 */
export const DEFAULT_TAP_MIN_PX = 44;

/** 測る画面の大きさ。いちばん狭いスマホ・ふつうのスマホ・GIGA 端末の Chromebook */
export const VIEWPORTS = [
  { name: 'S', width: 320, height: 568, label: '320×568（いちばん狭いスマホ）' },
  { name: 'M', width: 375, height: 667, label: '375×667（スマホ）' },
  { name: 'C', width: 1366, height: 768, label: '1366×768（Chromebook）' },
];

/** quality.config.json を読む。無い・壊れているときは {}（測るのはやめない） */
export function readConfig(repoDir, read = fs.readFileSync) {
  try { return JSON.parse(read(path.join(repoDir, 'quality.config.json'), 'utf8')) || {}; }
  catch { return {}; }
}

/**
 * タップ領域の下限と、その値がどこから来たか。
 * 引数 > quality.config.json の measure.tapMinPx > 既定（44）。
 */
export function resolveTapMin({ cli, config } = {}) {
  const n = Number(cli);
  if (cli !== undefined && cli !== null && Number.isFinite(n) && n > 0) return { px: n, source: '--tap-min の指定' };
  const fromConfig = Number(config?.measure?.tapMinPx);
  if (Number.isFinite(fromConfig) && fromConfig > 0) return { px: fromConfig, source: 'quality.config.json の measure.tapMinPx' };
  return { px: DEFAULT_TAP_MIN_PX, source: '既定（GIGA Standard v5 §7 の実測の値。新しく作るアプリは 48 を quality.config.json に書く）' };
}

/** Google Apps Script のアプリか。手元では google.script.run が無いので、画面を開いても動かない */
export function isGasApp(repoDir, exists = fs.existsSync) {
  return exists(path.join(repoDir, 'appsscript.json'));
}

/** Vite などの、ビルド前の入口か（/src/main.tsx のような、ブラウザがそのままでは読めないものを指している） */
export function isBuildEntry(html) {
  return /<script[^>]*\bsrc=["'](?:\.?\/)?src\/[^"']+["']/i.test(html)
    || /<script[^>]*\bsrc=["'][^"']+\.(?:tsx|jsx|ts)(?:\?[^"']*)?["']/i.test(html);
}

/**
 * どのフォルダを配って開くか。
 *   dist/index.html が在れば dist（ビルドする repo は、ビルドしたものが本番と同じ）
 *   直下に index.html が在れば直下（ただし、ビルド前の入口なら止める）
 *   docs/index.html が在れば docs
 * どれも無ければ、理由つきで止める（推測で別のものを測らない）。
 * ⚠️ 「package.json に build がある」だけでは、ビルド前の入口とは決めない。build で
 *    SW の版を刻むだけの repo は、直下の index.html がそのまま配っているものである。
 */
export function pickRoot(repoDir, { exists = fs.existsSync, read = fs.readFileSync } = {}) {
  const has = (p) => exists(path.join(repoDir, p));
  const text = (p) => { try { return String(read(path.join(repoDir, p), 'utf8')); } catch { return ''; } };
  let scripts = {};
  try { scripts = JSON.parse(text('package.json')).scripts || {}; } catch { /* package.json が無い repo もある */ }
  if (has('dist/index.html')) {
    return { root: 'dist', why: scripts.build ? 'ビルドした成果物（⚠️ 直したあとに npm run build を走らせてから測ること）' : 'ビルドした成果物' };
  }
  if (has('index.html') && isBuildEntry(text('index.html'))) {
    return { error: 'dist/ がありません。先に npm run build を走らせてください（直下の index.html はビルド前の入口です）' };
  }
  if (has('index.html')) return { root: '.', why: 'リポジトリ直下の index.html' };
  if (has('docs/index.html')) return { root: 'docs', why: 'docs/index.html（Pages の配信元）' };
  return { error: '開くページ（index.html）が見つかりません。--root で配るフォルダを指定してください' };
}

/* ── 外への通信（standards/web/verify-no-external.mjs と同じ決まり）──────────
 * ⚠️ 写しである。このスキルは配布先へ単独で配られ、standards/web/ は配られないので
 *    import できない。同じ結果になることは tools/lib/measure-parity.test.mjs が見ている。 */

/** quality.config.json の securityExceptions で、理由つきで許した外部ホスト */
export function declaredHosts(config) {
  const rows = Array.isArray(config?.securityExceptions) ? config.securityExceptions : [];
  return rows
    .filter((r) => r && r.rule === 'external-runtime-host' && typeof r.value === 'string')
    .map((r) => r.value.trim().toLowerCase())
    .filter(Boolean);
}

/** 記録した URL のうち、宣言していない外部ホスト（ホストごとに最初の 1 件） */
export function undeclared(urls, pageOrigin, allowed) {
  const ok = new Set(allowed.map((h) => h.toLowerCase()));
  const self = (() => { try { return new URL(pageOrigin).host.toLowerCase(); } catch { return ''; } })();
  const found = new Map();
  for (const u of urls) {
    let host;
    try {
      const parsed = new URL(u);
      if (!/^https?:$/.test(parsed.protocol)) continue;   // data: blob: about: は外に出ない
      host = parsed.host.toLowerCase();
    } catch { continue; }
    if (host === self) continue;
    if (ok.has(host)) continue;
    if ([...ok].some((a) => host === a || host.endsWith(`.${a}`))) continue;
    if (!found.has(host)) found.set(host, u);
  }
  return [...found].map(([host, url]) => ({ host, url }));
}

/**
 * Playwright の既定でブラウザを起こせなかったときに試す実行ファイル。
 * ⚠️ リポジトリが自分の playwright を持っていると、その版が探すブラウザと、
 *    環境に入っているブラウザの版が食い違って起動できない（2026-11-30 に 2 本で起きた）。
 *    そのときは、環境に入っているブラウザを名指しで起こす。
 */
export function browserCandidates(env = process.env, { exists = fs.existsSync, readdir = fs.readdirSync } = {}) {
  const out = [env.CHROME_PATH, env.CHROMIUM_PATH].filter(Boolean);
  const root = env.PLAYWRIGHT_BROWSERS_PATH || '/opt/pw-browsers';
  for (const link of ['chromium', 'chromium_headless_shell']) out.push(path.join(root, link));
  let dirs = [];
  try { dirs = readdir(root).sort().reverse(); } catch { /* 無い環境もある */ }
  for (const d of dirs) {
    for (const rel of ['chrome-linux64/chrome', 'chrome-linux/chrome', 'chrome-headless-shell-linux64/chrome-headless-shell']) {
      if (/^chromium(_headless_shell)?-\d+$/.test(d)) out.push(path.join(root, d, rel));
    }
  }
  return [...new Set(out)].filter((p) => exists(p));
}

/**
 * 判定ちがいとわかっているものを、理由つきで外す（quality.config.json の measure.ignore）。
 *   { "kind": "contrast" | "tap" | "overflow", "selector": "#start-count", "reason": "…" }
 * selector は、見つかったものの selector の末尾と一致したものを外す。
 * ⚠️ reason の無い行は使わない（理由の無い除外は、測っていないのと同じになる）。
 */
export function ignoreRules(config) {
  const rows = Array.isArray(config?.measure?.ignore) ? config.measure.ignore : [];
  return rows.filter((r) => r && typeof r.selector === 'string' && r.selector.trim()
    && typeof r.reason === 'string' && r.reason.trim()
    && ['contrast', 'tap', 'overflow'].includes(r.kind));
}
export function isIgnored(kind, selector, rules) {
  return rules.some((r) => r.kind === kind && String(selector).endsWith(r.selector.trim()));
}

/** 既知の害の無いエラーとして quality.config.json の measure.ignoreErrors（正規表現）に書いたものか */
export function ignoredError(message, config) {
  const pats = Array.isArray(config?.measure?.ignoreErrors) ? config.measure.ignoreErrors : [];
  return pats.some((p) => { try { return new RegExp(p).test(message); } catch { return false; } });
}

/**
 * 結果を人が読む形にし、終わり方を決める。
 *   0 … 測れて、見つかったものが無い
 *   1 … 見つかったものがある（直すもの）
 *   2 … 測れなかった（ブラウザが無い・画面が開かない・何も描かれていない・辿れない画面がある）
 * ⚠️ 2 を合格と読まないこと。「0 件でした」は、測れていなければ何の証拠にもならない。
 */
export function summarize(report) {
  const lines = [];
  const notMeasured = [...(report.notMeasured ?? [])];
  const views = report.viewports ?? [];
  for (const v of views) {
    const s = v.scan;
    if (!s) continue;
    if (!(s.textChars > 0) && !(s.checked?.taps > 0)) notMeasured.push(`${v.name}: 画面に何も描かれていません（読みこみの失敗か、開く場所の取りちがえ）`);
  }
  const opened = report.root ? `${report.root} を配って開いた。` : '';
  lines.push(`画面の実測（${opened}タップ領域の下限 ${report.tapMin?.px ?? '?'}px: ${report.tapMin?.source ?? ''}）`);
  /* 見つかったものは、種類ごとにまとめる。同じものが 3 つの大きさで出たら 1 行にし、
     どの大きさで出たかを添える（数字は、いちばん狭い画面で見たときのもの） */
  const CATS = ['タップ領域が小さい', '文字が背景と見分けにくい', '横にはみ出している', 'JS のエラー', 'CSP 違反', '宣言していない外部への通信（Zero-CDN）'];
  const found = new Map(CATS.map((c) => [c, new Map()]));
  const note = (cat, key, text, view) => {
    const m = found.get(cat);
    if (!m.has(key)) m.set(key, { text, views: [] });
    if (!m.get(key).views.includes(view)) m.get(key).views.push(view);
  };
  const rules = ignoreRules(report.config);
  const ignored = new Set();
  for (const v of views) {
    const tag = `${v.name}${v.colorScheme === 'dark' ? '（暗）' : ''}`;
    lines.push('', `■ ${v.label ?? v.name}${v.colorScheme === 'dark' ? '・暗い配色' : ''}`
      + (v.scan ? `  タップ ${v.scan.checked?.taps ?? 0} 個・文字 ${v.scan.checked?.texts ?? 0} か所を見た` : '')
      + (v.screenshot ? `\n  画面写真: ${v.screenshot}` : ''));
    const s = v.scan ?? {};
    for (const t of s.taps ?? []) if (isIgnored('tap', t.selector, rules)) ignored.add(`tap ${t.selector}`); else note(CATS[0], `${t.selector}|${t.label}`, `${t.selector}「${t.label}」 ${Math.round(t.width)}×${Math.round(t.height)}px`, tag);
    for (const c of s.contrast ?? []) if (isIgnored('contrast', c.selector, rules)) ignored.add(`contrast ${c.selector}`); else note(CATS[1], `${c.selector}|${c.text}`, `${c.selector}「${c.text}」 ${c.ratio}（${c.required} 以上が要る） 文字 ${c.color} / 背景 ${c.background}`, tag);
    for (const o of s.overflow?.offenders ?? []) if (isIgnored('overflow', o.selector, rules)) ignored.add(`overflow ${o.selector}`); else note(CATS[2], o.selector, `${o.selector}（右端 ${Math.round(o.right)}px / 画面 ${s.overflow.clientWidth}px）`, tag);
    for (const e of v.errors ?? []) note(CATS[3], e, e, tag);
    for (const e of v.csp ?? []) note(CATS[4], e, e, tag);
    for (const e of v.external ?? []) note(CATS[5], e.host, `${e.host}  ${e.url}`, tag);
    if (s.skipped?.imageBackgrounds) lines.push(`  （背景が画像の文字 ${s.skipped.imageBackgrounds} か所は判定していない。画面写真で見ること）`);
  }
  let findings = 0;
  for (const [cat, m] of found) {
    if (!m.size) continue;
    findings += m.size;
    lines.push('', `${cat}（${m.size} 件）`, ...[...m.values()].map((f) => `  ${f.text}  [${f.views.join('・')}]`));
  }
  if (ignored.size) {
    lines.push('', `（理由つきで外したもの ${ignored.size} 件。quality.config.json の measure.ignore）`,
      ...rules.filter((r) => [...ignored].some((k) => k.startsWith(r.kind) && k.endsWith(r.selector.trim())))
        .map((r) => `  ${r.kind} ${r.selector} — ${r.reason}`));
  }
  if (notMeasured.length) lines.push('', `⛔ 測れなかったもの（${notMeasured.length} 件）。合格ではありません`, ...notMeasured.map((m) => `  ${m}`));
  const code = notMeasured.length ? 2 : (findings ? 1 : 0);
  lines.push('', code === 0
    ? '✅ 見つかったものはありません。画面写真も開いて、見た目を自分の目で確かめること'
    : code === 1 ? `❌ 直すものが ${findings} 件あります。直したら、もう一度測ること`
      : '⛔ 測れていません。上の理由を直してから、もう一度測ること');
  return { lines, code, findings };
}
