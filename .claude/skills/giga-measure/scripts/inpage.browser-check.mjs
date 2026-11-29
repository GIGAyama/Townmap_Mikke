/* =====================================================================
 * inpage.browser-check.mjs — inpage.mjs（scanPage）を本物のブラウザで確かめる
 * =====================================================================
 *
 *   node --test standards/skills/giga-measure/scripts/inpage.browser-check.mjs
 *   （配布先では .claude/skills/giga-measure/scripts/ の下）
 *
 * ⚠️ わざと *.test.mjs という名前にしていない。
 *    このファイルは 44 本のリポジトリの .claude/ と .agents/ に配られる。
 *    素の `node --test` は *.test.mjs を勝手に拾うので、ブラウザの入っていない
 *    CI がいきなり赤くなる。ブラウザのある場所で、名指しで走らせるもの。
 *
 * ⚠️ playwright が読めなければ「飛ばす」のではなく「落とす」。
 *    名指しで走らせる以上、読めないのは入れ忘れである。飛ばすと入れ忘れたまま緑になる。
 *
 * ⚠️ 期待値は「たぶん通る」ではなく、WCAG の式で出した数字を書く（式を横に添えた）。
 *    測る道具が嘘をつくと、直した側はその嘘の合格を信じて公開してしまう。
 *    キャンバスは α を 1/255 刻みで持つので、0.5 は 128/255、0.3 は 77/255 として計算してある。
 *
 * ⚠️ 資料に外部の URL を書かない（各リポジトリの品質ゲートが「外部参照」として拾う）。
 *    絵の背景は data: の 1px GIF で作る。入力欄の案内も個人情報らしい言葉にしない。
 * ===================================================================== */
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import path from 'node:path';
import { scanPage } from './inpage.mjs';

/* playwright は、このスクリプトの隣ではなく「作業中のリポジトリ」に入っていることが多い。
   スクリプトの置き場所から探して、無ければ作業ディレクトリから探しなおす。 */
const loadPlaywright = () => {
  try {
    return createRequire(import.meta.url)('playwright');
  } catch {
    try {
      return createRequire(path.join(process.cwd(), 'noop.js'))('playwright');
    } catch {
      return null;
    }
  }
};

let browser;
before(async () => {
  const pw = loadPlaywright();
  if (!pw) {
    throw new Error(
      'playwright を読みこめない。このスクリプトの場所からも、作業ディレクトリからも見つからなかった。\n'
      + '  リポジトリの中で `npm i --no-save playwright` を実行してから、そのディレクトリで走らせなおす。\n'
      + '  ブラウザの無い CI では、このファイルを走らせない（*.test.mjs にしていないのはそのため）。',
    );
  }
  const executablePath = process.env.CHROME_PATH || process.env.CHROMIUM_PATH || undefined;
  browser = await pw.chromium.launch(executablePath ? { executablePath } : {});
});
after(async () => {
  if (browser) await browser.close();
});

/** 余白と書体だけをそろえた 1 枚。body に地の色は付けない（根元の白を確かめるため） */
const page = (body) => `<!doctype html><html lang="ja"><head><meta charset="utf-8"><style>
  body { margin: 0; font: 16px/1.5 sans-serif; color: #000 }
</style></head><body>${body}</body></html>`;

async function measure(doc, { width = 320, height = 568, colorScheme = 'light' } = {}, opts = { tapMinPx: 44 }) {
  const tab = await browser.newPage({ viewport: { width, height }, colorScheme });
  try {
    await tab.setContent(doc);
    return await tab.evaluate(scanPage, opts);
  } finally {
    await tab.close();
  }
}
const sel = (rows) => rows.map((r) => r.selector);
const WIDE = { width: 1366, height: 768 };
const GIF = 'data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7';

test('タップ領域: 小さいものだけを出す。使えないもの・見えないもの・文の中のリンクは数えない', async () => {
  const r = await measure(page(`
    <style>
      .hit { position: relative; width: 24px; height: 24px; padding: 0 }
      .hit::after { content: ""; position: absolute; left: 50%; top: 50%; width: 48px; height: 48px; transform: translate(-50%, -50%) }
    </style>
    <button id="small" style="width:40px;height:40px">A</button>
    <button id="ok" style="width:44px;height:44px">B</button>
    <button id="off" disabled style="width:30px;height:30px">C</button>
    <div id="aria-off" role="button" aria-disabled="true" style="width:20px;height:20px">D</div>
    <button id="gone" style="display:none;width:10px;height:10px">E</button>
    <p>ここを <a id="inline" href="#next">おす</a> と すすみます。</p>
    <p><a id="solo" href="#back">もどる</a></p>
    <label style="display:flex;align-items:center;width:200px;height:48px">
      <input id="cb" type="checkbox" style="width:16px;height:16px;margin:0">えらぶ
    </label>
    <button id="hit" class="hit">×</button>`));

  // #solo は文の中ではない（同じ段落にほかの文字が無い）ので、例外にしない
  assert.deepEqual(sel(r.taps), ['#small', '#solo']);
  assert.deepEqual(r.taps[0], { selector: '#small', label: 'A', width: 40, height: 40 });
  assert.equal(r.taps[1].label, 'もどる');
  assert.ok(r.taps[1].height < 43.5, `文字だけのリンクの高さ ${r.taps[1].height}px は 44px に届かないはず`);
  /* 測ったのは #small #ok #solo #cb #hit の 5 つ。
     #off（disabled）#aria-off #gone（display:none）#inline（文の中）は数えない。
     #cb は 16px でも囲みの label が 200×48、#hit は ::after が 48×48 なので足りる */
  assert.equal(r.checked.taps, 5);
});

test('タップ領域: pointer-events: none の中のボタンは押せないので数えない（文字は測る）', async () => {
  /* 2026-11-30、KAKE_Master の後ろに重ねた飾りのカードの中のボタン（41×41）を数えていた */
  const r = await measure(page(`
    <div id="behind" style="pointer-events:none">
      <button id="ghost" style="width:20px;height:20px;color:#999;background:#fff">x</button>
    </div>
    <button id="real" style="width:20px;height:20px">y</button>`));
  assert.deepEqual(sel(r.taps), ['#real']);
  assert.equal(r.checked.taps, 1);
  // 押せなくても見えている字は読まれる。コントラストからは外さない
  assert.ok(r.contrast.some((c) => c.selector.includes('#ghost')), JSON.stringify(r.contrast));
});

test('タップ領域: 既定の遊びは 0.5px。tapSlackPx で変えられ、閾値を渡し忘れたら止まる', async () => {
  const doc = page(`
    <button id="a" style="width:43.6px;height:43.6px">a</button>
    <button id="b" style="width:43.4px;height:44px">b</button>`);
  assert.deepEqual(sel((await measure(doc)).taps), ['#b']); // 43.6 ≥ 44 − 0.5、43.4 < 43.5
  assert.deepEqual(sel((await measure(doc, {}, { tapMinPx: 44, tapSlackPx: 0 })).taps), ['#a', '#b']);
  // 閾値が無いと NaN と比べることになり、1 件も出ない。それを「合格」と読ませない
  await assert.rejects(measure(doc, {}, {}), /tapMinPx/);
});

test('コントラスト: WCAG AA を式どおりに測り、測れないものは数えない', async () => {
  const r = await measure(page(`
    <style>#ph::placeholder { color: #bbb }</style>
    <p id="c777" style="color:#777">ねずみいろ</p>
    <p id="c767676" style="color:#767676">ぎりぎり とおる</p>
    <p id="big" style="color:#949494;font-size:24px">おおきな もじ</p>
    <p id="half" style="color:rgba(0,0,0,0.5)">はんとうめいの もじ</p>
    <div style="background:rgba(0,0,0,0.5)"><p id="onhalf" style="color:#fff">はんとうめいの じ</p></div>
    <div style="background:#000"><div style="background:rgba(255,255,255,0.3)"><p id="veil" style="color:#000">うすい まく</p></div></div>
    <div style="background:linear-gradient(#000, #fff)"><p id="grad" style="color:#fff">グラデーション</p></div>
    <p id="ok-dark" style="color:oklch(0.2 0 0)">こい もじ</p>
    <p id="ok-light" style="color:oklch(0.7 0 0)">うすい もじ</p>
    <p id="mix" style="color:color-mix(in srgb, #000 50%, #fff)">まぜた いろ</p>
    <p id="party" style="color:#fff">🎉🎉</p>
    <div style="opacity:0.4"><p id="dim" style="color:#000">うすく した もじ</p></div>
    <div style="background:#000"><div style="background:#fff;opacity:0.5"><p id="dimcard" style="color:#000">うすく した カード</p></div></div>
    <div style="background:#fff url(${GIF})"><p id="pic" style="color:#ccc">え の うえ</p></div>
    <div style="background:url(${GIF})"><div style="background:#fff"><p id="card" style="color:#777">え を かくした カード</p></div></div>
    <svg width="240" height="40"><text id="svgt" x="0" y="28" fill="#999" style="color:#000">SVG の もじ</text></svg>
    <button id="off" disabled style="color:#ccc;background:#fff">つかえない</button>
    <div aria-disabled="true"><span id="aria-off" style="color:#ccc">おせない</span></div>
    <input id="ph" placeholder="ここに かく" style="color:#000;background:#fff">`), WIDE);

  const got = Object.fromEntries(r.contrast.map((c) => [c.selector, c]));
  const fails = (id, ratio, extra = {}) => {
    assert.ok(got[id], `${id} は基準に届かないので出るはず`);
    assert.equal(got[id].ratio, ratio, `${id} の比`);
    for (const [k, v] of Object.entries(extra)) assert.equal(got[id][k], v, `${id} の ${k}`);
  };
  assert.deepEqual(Object.keys(got).sort(), [
    '#c777', '#card', '#dim', '#grad', '#half', '#mix', '#ok-light', '#onhalf', '#ph', '#svgt', '#veil',
  ]);

  // #777 = 119 → 4.478。4.5 にわずかに届かない（#767676 = 118 は 4.542 で出ない）
  fails('#c777', 4.48, {
    text: 'ねずみいろ', required: 4.5, color: 'rgb(119, 119, 119)',
    background: 'rgb(255, 255, 255)', fontSizePx: 16, bold: false,
  });
  // 半透明の文字は地に重ねてから測る。黒 128/255 を白に → 127 → 4.00
  fails('#half', 4, { background: 'rgb(255, 255, 255)' });
  /* 半透明の地は、その下（根元の白）に重ねてから測る。重ねずに「黒の地」と読むと 21 で通ってしまう
     （KANA_Master の旧版は、祖先に不透明な地が無いとき半透明の層をそのまま返していた） */
  fails('#onhalf', 4, { background: 'rgb(127, 127, 127)' });
  /* 黒の上の白 30%。正しくは 77 の灰色 → 黒の文字と 2.48。
     α でもう一度割ると白（255）に化けて 21 で通る。manuscript-paper-lite が踏んだ穴 */
  fails('#veil', 2.48, { background: 'rgb(77, 77, 77)' });
  // グラデーションは止まりの色の全部を見る。白の止まりで 1.00（最初の黒だけ見ると 21 で通る）
  fails('#grad', 1, { background: 'rgb(255, 255, 255)' });
  // oklch(0.7 0 0) = rgb(158) → 2.68。数字をそのまま rgb と読むと「ほぼ黒」になって通る
  fails('#ok-light', 2.68);
  // color-mix(… #000 50%, #fff) = rgb(128) → 3.95
  fails('#mix', 3.95);
  // 祖先の opacity:0.4 は文字にも掛かる。黒 40% を白に → 153 → 2.85
  fails('#dim', 2.85);
  // 絵の背景でも、手前の不透明なカードで隠れていれば測る（#777 → 4.48）
  fails('#card', 4.48);
  // SVG の文字は fill で塗られる。color（#000）を読むと 21 で通ってしまう。#999 → 2.85
  fails('#svgt', 2.85, { color: 'rgb(153, 153, 153)' });
  // プレースホルダは ::placeholder の色で。#bbb → 1.92
  fails('#ph', 1.92, { text: 'ここに かく', color: 'rgb(187, 187, 187)' });

  /* 出ないもの:
     #c767676 4.54 / #big 24px で 3.03 ≥ 3.0 / #ok-dark oklch(0.2 0 0) = rgb(22) → 18.1
     #dimcard 白いカードごと 50% にして黒の地に置く → 文字は黒・地は 127.5 で 5.28。
       opacity を文字にだけ掛けると地が白のまま残り、3.98 の誤報になる
     #party 絵文字だけ（フォント自身の色で描かれる）/ #off #aria-off 使えない部品
     #pic 絵の地が透けている → 判定せず skipped に数える */
  assert.equal(r.skipped.imageBackgrounds, 1);
  // 比を出せたのは 15 個（上の 11 個＋ #c767676 #big #ok-dark #dimcard）
  assert.equal(r.checked.texts, 15);
});

test('コントラスト: 同じ場所・同じ文字の失敗は 1 件にまとめ、body に直接書いた文字も測る', async () => {
  const r = await measure(page(`
    <style>body { color: #aaa }</style>
    じかに かいた もじ
    <section><div><p><span style="color:#999">おなじ もじ</span></p></div></section>
    <section><div><p><span style="color:#999">おなじ もじ</span></p></div></section>`));
  // 名前は 3 段まで。2 つの span は section の違いが 4 段めにあるので、同じ名前になる
  assert.deepEqual(r.contrast.map((c) => [c.selector, c.text, c.ratio]), [
    ['html > body', 'じかに かいた もじ', 2.32], // #aaa = 170 → 2.32
    ['div > p > span', 'おなじ もじ', 2.85], // #999 = 153 → 2.85
  ]);
  assert.equal(r.checked.texts, 3);
});

test('コントラスト: color-scheme で暗い配色を選んだページは、暗いキャンバスの上で測る', async () => {
  /* 根元が dark だけなら、好みが明るくても Chromium はキャンバスに rgb(18,18,18) を敷き、
     既定の文字を白にする。白のキャンバスのつもりで測ると、既定の白い文字が「比 1.0」の誤報になり、
     #555 は 7.46 で通ってしまう。正しくは 白 18.73（通る）／ #555 は 2.51（出る） */
  const darkOnly = await measure(`<!doctype html><html style="color-scheme: dark"><body>
    <p id="night">よる の もじ</p><p id="gray" style="color:#555">くらい もじ</p></body></html>`);
  assert.deepEqual(darkOnly.contrast.map((c) => [c.selector, c.ratio, c.background]), [['#gray', 2.51, 'rgb(18, 18, 18)']]);
  assert.equal(darkOnly.checked.texts, 2);

  // light dark（<meta> で宣言）は好みに従う。どちらの好みでも、既定の色の文字は読める
  const both = `<!doctype html><html><head><meta name="color-scheme" content="light dark"></head><body>
    <p id="t">よる も ひる も</p></body></html>`;
  for (const colorScheme of ['dark', 'light']) {
    const r = await measure(both, { colorScheme });
    assert.deepEqual(r.contrast, [], `好みが ${colorScheme} のとき`);
    assert.equal(r.checked.texts, 1);
  }
});

test('はみ出し: 320px で 400px の箱を名指しし、1366px では何も出さない', async () => {
  const doc = page('<div id="wide" style="width:400px;height:20px"><div id="inner" style="width:380px;height:10px"></div></div>');
  const narrow = await measure(doc);
  assert.equal(narrow.overflow.clientWidth, 320);
  assert.equal(narrow.overflow.scrollWidth, 400);
  // 中の #inner もはみ出しているが、いちばん外側だけを出す
  assert.deepEqual(narrow.overflow.offenders, [{ selector: '#wide', right: 400 }]);

  const wide = await measure(doc, WIDE);
  assert.equal(wide.overflow.clientWidth, 1366);
  assert.equal(wide.overflow.scrollWidth, 1366);
  assert.deepEqual(wide.overflow.offenders, []);
});

test('はみ出し: 横スクロールの箱の中と、画面に貼りついたもの（fixed）は原因に数えない', async () => {
  const alone = await measure(page('<div style="overflow-x:auto"><div style="width:400px;height:20px"></div></div>'));
  assert.equal(alone.overflow.scrollWidth, 320);
  assert.deepEqual(alone.overflow.offenders, []);

  // 別のものがはみ出して走査が動いたときも、箱の中の 600px と fixed の帯は名指ししない
  const mixed = await measure(page(`
    <div id="cause" style="width:360px;height:10px"></div>
    <div style="overflow-x:auto"><div id="scrolled" style="width:600px;height:20px"></div></div>
    <div id="pinned" style="position:fixed;left:280px;top:0;width:100px;height:10px"></div>`));
  assert.equal(mixed.overflow.scrollWidth, 360);
  assert.deepEqual(mixed.overflow.offenders, [{ selector: '#cause', right: 360 }]);
});

test('真っ白な画面: <body></body> は textChars 0。何も測っていないことが数で分かる', async () => {
  const r = await measure('<body></body>');
  assert.equal(r.textChars, 0);
  // 返す形そのものも、ここで固定する（呼ぶ側はこの形を読む）
  assert.deepEqual(r, {
    textChars: 0,
    checked: { taps: 0, texts: 0 },
    taps: [],
    contrast: [],
    skipped: { imageBackgrounds: 0 },
    overflow: { scrollWidth: 320, clientWidth: 320, offenders: [] },
  });
});
