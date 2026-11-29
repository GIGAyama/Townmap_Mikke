import test from 'node:test';
import assert from 'node:assert/strict';
import {
  browserCandidates, ignoreRules, isBuildEntry, DEFAULT_TAP_MIN_PX, VIEWPORTS, declaredHosts, ignoredError, isGasApp, pickRoot, resolveTapMin, summarize, undeclared,
} from './measure-lib.mjs';

/* files: 在るファイルの一覧（配列）か、{ パス: 中身 }。pkg は package.json の中身 */
const fsOf = (files, pkg) => {
  const map = Array.isArray(files) ? Object.fromEntries(files.map((f) => [f, '<p>x</p>'])) : files;
  return {
    exists: (p) => Object.keys(map).some((f) => p === `/r/${f}`),
    read: (p) => {
      if (p === '/r/package.json') { if (!pkg) throw new Error('no package.json'); return JSON.stringify(pkg); }
      const hit = Object.keys(map).find((f) => p === `/r/${f}`);
      if (hit === undefined) throw new Error('ENOENT');
      return map[hit];
    },
  };
};
const VITE_ENTRY = '<div id="root"></div><script type="module" src="/src/main.tsx"></script>';

test('タップ領域の下限: 引数 > quality.config.json > 既定 44（どこから来た値かも返す）', () => {
  assert.equal(DEFAULT_TAP_MIN_PX, 44);
  assert.deepEqual(resolveTapMin({ cli: '48', config: { measure: { tapMinPx: 44 } } }).px, 48);
  assert.equal(resolveTapMin({ config: { measure: { tapMinPx: 48 } } }).px, 48);
  assert.match(resolveTapMin({ config: { measure: { tapMinPx: 48 } } }).source, /quality\.config\.json/);
  const def = resolveTapMin({ config: {} });
  assert.equal(def.px, 44);
  assert.match(def.source, /既定/);
  /* 壊れた値で 0px（＝何でも合格）にしない */
  assert.equal(resolveTapMin({ cli: 'abc', config: { measure: { tapMinPx: 0 } } }).px, 44);
});

test('配るフォルダ: dist があれば dist、ビルド前の入口しか無ければ止める（ビルド前の入口を測らない）', () => {
  assert.equal(pickRoot('/r', fsOf({ 'dist/index.html': '<p>x</p>', 'index.html': VITE_ENTRY }, { scripts: { build: 'vite build' } })).root, 'dist');
  assert.match(pickRoot('/r', fsOf(['dist/index.html'], { scripts: { build: 'vite build' } })).why, /npm run build/);
  assert.match(pickRoot('/r', fsOf({ 'index.html': VITE_ENTRY }, { scripts: { build: 'vite build' } })).error, /npm run build/);
  /* build で SW の版を刻むだけの repo は、直下の index.html がそのまま配っているもの */
  assert.equal(pickRoot('/r', fsOf({ 'index.html': '<script src="app.js"></script>' }, { scripts: { build: 'node tools/build-sw.mjs' } })).root, '.');
  assert.equal(pickRoot('/r', fsOf(['index.html'], null)).root, '.');
  assert.equal(pickRoot('/r', fsOf(['docs/index.html'], null)).root, 'docs');
  assert.match(pickRoot('/r', fsOf([], null)).error, /index\.html/);
});

test('GAS のアプリは見分ける（手元では開けない）', () => {
  assert.equal(isGasApp('/r', (p) => p.endsWith('appsscript.json')), true);
  assert.equal(isGasApp('/r', () => false), false);
});

test('外への通信: 自分自身・data: は数えない。宣言したホストとその子は許す。ホストごとに 1 件', () => {
  const config = { securityExceptions: [{ rule: 'external-runtime-host', value: 'Example.com', reason: '理由' }, { rule: 'other', value: 'x.test' }] };
  assert.deepEqual(declaredHosts(config), ['example.com']);
  const found = undeclared([
    'http://127.0.0.1:8080/app.js', 'data:image/png;base64,AAAA', 'https://cdn.example.com/a.js',
    'https://cdn.jsdelivr.net/npm/x.js', 'https://cdn.jsdelivr.net/npm/y.js', 'https://fonts.googleapis.com/css2',
  ], 'http://127.0.0.1:8080/', declaredHosts(config));
  assert.deepEqual(found.map((f) => f.host), ['cdn.jsdelivr.net', 'fonts.googleapis.com']);
});

test('害の無いエラーの除外は、正規表現で書いたものだけ（壊れた正規表現は無視して、除外しない）', () => {
  const config = { measure: { ignoreErrors: ['favicon\\.ico', '(broken'] } };
  assert.equal(ignoredError('GET /favicon.ico 404', config), true);
  assert.equal(ignoredError('TypeError: x is undefined', config), false);
  assert.equal(ignoredError('anything', {}), false);
});

const scan = (over = {}) => ({
  textChars: 120, checked: { taps: 5, texts: 12 }, taps: [], contrast: [], skipped: { imageBackgrounds: 0 },
  overflow: { scrollWidth: 320, clientWidth: 320, offenders: [] }, ...over,
});
const view = (over = {}) => ({ ...VIEWPORTS[0], colorScheme: 'light', screenshot: '/tmp/S.png', errors: [], csp: [], external: [], scan: scan(), ...over });
const tapMin = { px: 44, source: '既定' };

test('終わり方: 見つからなければ 0、見つかれば 1、測れなければ 2（2 は合格ではない）', () => {
  assert.equal(summarize({ root: '.', tapMin, viewports: [view()] }).code, 0);
  const one = summarize({ root: '.', tapMin, viewports: [view({ scan: scan({ taps: [{ selector: 'button#go', label: 'はじめる', width: 40, height: 40 }] }) })] });
  assert.equal(one.code, 1);
  assert.match(one.lines.join('\n'), /button#go「はじめる」 40×40px/);
  assert.equal(summarize({ root: '.', tapMin, viewports: [view({ errors: ['TypeError: boom'] })] }).code, 1);
  assert.equal(summarize({ root: '.', tapMin, viewports: [view({ external: [{ host: 'cdn.jsdelivr.net', url: 'https://cdn.jsdelivr.net/x' }] })] }).code, 1);
  const two = summarize({ root: '.', tapMin, viewports: [view()], notMeasured: ['S: --click "#x" を押せませんでした'] });
  assert.equal(two.code, 2);
  assert.match(two.lines.join('\n'), /合格ではありません/);
});

test('何も描かれていない画面は、見つかったもの 0 件でも「測れなかった」にする', () => {
  const blank = summarize({ root: '.', tapMin, viewports: [view({ scan: scan({ textChars: 0, checked: { taps: 0, texts: 0 } }) })] });
  assert.equal(blank.code, 2);
  assert.match(blank.lines.join('\n'), /何も描かれていません/);
});

test('記録に、しきい値の出どころと画面写真の場所を出す（自分の目で見るため）', () => {
  const out = summarize({ root: 'dist', tapMin: { px: 48, source: 'quality.config.json の measure.tapMinPx' }, viewports: [view()] });
  const text = out.lines.join('\n');
  assert.match(text, /dist を配って開いた。タップ領域の下限 48px: quality\.config\.json/);
  assert.match(text, /画面写真: \/tmp\/S\.png/);
});

test('ビルド前の入口の見分け（/src/ の下や .tsx を指す script）', () => {
  assert.equal(isBuildEntry(VITE_ENTRY), true);
  assert.equal(isBuildEntry('<script type="module" src="./src/main.js"></script>'), true);
  assert.equal(isBuildEntry('<script type="module" src="/app.tsx"></script>'), true);
  assert.equal(isBuildEntry('<script src="js/app.js"></script><script src="./assets/index-abc.js"></script>'), false);
});

test('同じものが 3 つの大きさで出たら 1 行にまとめ、どの大きさで出たかを添える', () => {
  const tap = { selector: 'a.brand', label: 'トップ', width: 153, height: 42 };
  const out = summarize({ root: '.', tapMin, viewports: [
    view({ scan: scan({ taps: [tap] }) }),
    view({ ...VIEWPORTS[1], scan: scan({ taps: [{ ...tap, width: 160 }] }) }),
    view({ ...VIEWPORTS[2], scan: scan() }),
  ] });
  const text = out.lines.join('\n');
  assert.equal(out.findings, 1);
  assert.match(text, /タップ領域が小さい（1 件）\n  a\.brand「トップ」 153×42px  \[S・M\]/);
});

test('開けていないときに、どこを開いたかを言わない', () => {
  const out = summarize({ tapMin, viewports: [], notMeasured: ['Google Apps Script のアプリは、手元では開けません'] });
  assert.doesNotMatch(out.lines[0], /を配って開いた/);
  assert.equal(out.code, 2);
});

test('ブラウザの候補: 環境変数で名指しされたもの、環境に入っているもの（在るものだけ）', () => {
  const have = new Set(['/x/chrome', '/pw/chromium', '/pw/chromium-1243/chrome-linux64/chrome']);
  const got = browserCandidates({ CHROMIUM_PATH: '/x/chrome', PLAYWRIGHT_BROWSERS_PATH: '/pw' }, {
    exists: (p) => have.has(p),
    readdir: () => ['chromium-1243', 'ffmpeg-1011'],
  });
  assert.deepEqual(got, ['/x/chrome', '/pw/chromium', '/pw/chromium-1243/chrome-linux64/chrome']);
});

test('理由つきの除外: 理由の無い行・種類の違う行は使わない。外したものは記録に出す', () => {
  const config = { measure: { ignore: [
    { kind: 'contrast', selector: '#start-count', reason: 'グラデーションの暗い端で測っている。実際の画素は 5.30:1' },
    { kind: 'contrast', selector: '#no-reason' },
    { kind: 'color', selector: '#bad-kind', reason: 'x' },
  ] } };
  assert.equal(ignoreRules(config).length, 1);
  const contrast = (selector) => ({ selector, text: 'x', ratio: 3.1, required: 4.5, color: '#999', background: '#fff' });
  const out = summarize({ root: '.', tapMin, config, viewports: [view({ scan: scan({ contrast: [contrast('div > #start-count'), contrast('#no-reason')] }) })] });
  const text = out.lines.join('\n');
  assert.equal(out.findings, 1);
  assert.match(text, /#no-reason/);
  assert.match(text, /理由つきで外したもの 1 件[\s\S]*#start-count — グラデーション/);
  assert.equal(out.code, 1);
});
