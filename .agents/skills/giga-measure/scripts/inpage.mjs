/* =====================================================================
 * inpage.mjs — 実ブラウザの中で走らせる「見え方」の実測（giga-measure）
 * =====================================================================
 *
 *   import { scanPage } from './inpage.mjs';
 *   const r = await page.evaluate(scanPage, { tapMinPx: 44 });
 *
 * 測るもの: タップ領域・文字と地のコントラスト（WCAG AA）・横へのはみ出し・
 * 見えている文字の量（0 なら真っ白な画面）。
 *
 * ── なぜ 1 本の関数の中に全部あるのか ─────────────────
 * Playwright の evaluate がページへ送るのは「関数のソースの文字列」だけである。
 * import も、このファイルの上のほうに置いた定数も、ページの中には届かない。
 * 参照すると ReferenceError になるが、手元の node では動くので気づきにくい。
 * だから道具はすべて scanPage の中に置く。外へ出したくなっても出さないこと。
 *
 * ── どこから来たか ─────────────────────────────────
 * 艦隊のリポジトリで手書きされていた測定コードを 1 本にまとめた。
 * それぞれが別の落とし穴を踏んで直してあったので、直し方を寄せ集めてある。
 *   色の読み方・地の重ね方 … online-manuscript-paper-lite/tools/measure/scan.js
 *   絵文字・祖先の opacity … Qalc/tools/measure/inpage.js, KANA_Master/tools/measure-display.mjs
 *   SVG の文字は fill …… KANA_Master/tools/measure-display.mjs
 *   タップ領域・はみ出し … Qalc/tools/measure/inpage.js, Quoridor/tools/measure-lib.mjs
 *
 * ⚠️ ページを書き換えない。<style> も要素も差しこまない。CSP を張ったアプリでは
 *    違反が出るうえ、測っている画面そのものが変わる。キャンバスも文書には入れない。
 * ===================================================================== */
export function scanPage(opts) {
  const tapMin = Number(opts && opts.tapMinPx);
  const slack = opts && opts.tapSlackPx != null ? Number(opts.tapSlackPx) : 0.5;
  /* 閾値が無いまま比べると、相手が NaN になって 1 件も出ない。
     「0 件」は合格に見えるので、黙って進めずにここで止める。 */
  if (!(tapMin > 0) || !(slack >= 0)) {
    throw new Error(`scanPage: tapMinPx に正の数を渡すこと（受けとった値: ${JSON.stringify(opts)}）`);
  }

  /* ── 色 ───────────────────────────────────────────
     色は必ず 1px 塗って読む。Tailwind v4 は oklch() で書き出すので、数字を正規表現で
     拾うと oklch(0.554 0.046 257) を「ほぼ黒」と読み違える。lab() も color-mix() も
     名前の色も、ブラウザ自身に sRGB へ直させるのがいちばん確実。
     値は「アルファを掛けた」形（乗算済み）で持つ。重ねる計算がそのまま書ける。 */
  const cv = document.createElement('canvas');
  cv.width = cv.height = 1;
  const ctx = cv.getContext('2d', { willReadFrequently: true });
  const CLEAR = [0, 0, 0, 0];
  const WHITE = [255, 255, 255, 1];
  const SENTINEL = '#010203';
  const colors = new Map();
  const rgba = (s) => {
    if (colors.has(s)) return colors.get(s);
    ctx.fillStyle = SENTINEL;
    ctx.fillStyle = s;
    let out = null; // 読めない書き方。黒とみなして測ると、嘘の数字が出る
    if (ctx.fillStyle !== SENTINEL || s.trim().toLowerCase() === SENTINEL) {
      ctx.clearRect(0, 0, 1, 1);
      ctx.fillRect(0, 0, 1, 1);
      const d = ctx.getImageData(0, 0, 1, 1).data;
      const a = d[3] / 255;
      /* ⚠️ ここで a で割らない。getImageData が返すのは、もう「アルファで割った」値。
            割ると 2 度割りになり、半透明の白が 255 を超えて実際より明るく出る
            （bg-white/90 の帯が rgb(297,297,295) になり、比 3.19 が 4.45 に化けた）。 */
      const rgb = [d[0], d[1], d[2]];
      out = [rgb[0] * a, rgb[1] * a, rgb[2] * a, a];
    }
    colors.set(s, out);
    return out;
  };
  /** 上の色を下の色に重ねる（source-over。どちらも乗算済み） */
  const over = (t, b) => {
    const k = 1 - t[3];
    return [t[0] + b[0] * k, t[1] + b[1] * k, t[2] + b[2] * k, t[3] + b[3] * k];
  };
  /** opacity は中身をまとめて薄くする。乗算済みなので 4 つとも掛ければよい */
  const fade = (c, o) => (o === 1 ? c : c.map((v) => v * o));
  const lum = (c) => {
    const f = (v) => {
      v = Math.min(255, Math.max(0, v)) / 255;
      return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
    };
    return 0.2126 * f(c[0]) + 0.7152 * f(c[1]) + 0.0722 * f(c[2]);
  };
  const ratioOf = (a, b) => {
    const x = lum(a), y = lum(b);
    return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05);
  };

  /* background-image から、グラデーションの止まりの色を全部取り出す。
     color-mix( ) のように括弧が入れ子になるので、括弧は数えて対応をとる。
     色かどうかの判断は CSS.supports に任せる（in, to, deg, circle などを捨てる）。 */
  const colorTokens = (s, current) => {
    const out = [];
    const re = /#[0-9a-f]{3,8}\b|[a-z-]+\(?/gi;
    for (let m; (m = re.exec(s));) {
      let tok = m[0];
      if (tok.endsWith('(')) {
        if (/gradient\($/i.test(tok)) continue; // グラデーションの中へ読み進める
        let depth = 1, i = re.lastIndex;
        for (; i < s.length && depth; i++) depth += s[i] === '(' ? 1 : s[i] === ')' ? -1 : 0;
        tok = s.slice(m.index, i);
        re.lastIndex = i;
      }
      tok = tok.replace(/\bcurrentcolor\b/gi, current); // Chrome は計算値で解決済み。ほかの道具向けの保険
      if (CSS.supports('color', tok)) out.push(tok);
    }
    return out;
  };

  /* ── 要素ごとの地と opacity ────────────────────────
     同じ祖先が何百回も聞かれるので覚えておく。 */
  const layers = new Map();
  const layerOf = (n) => {
    let v = layers.get(n);
    if (v) return v;
    const cs = getComputedStyle(n);
    const contents = cs.display === 'contents'; // 箱を作らないので、地も opacity も描かれない
    // CSS の地が描かれるのは箱だけ。SVG の中の要素（外側の <svg> 以外）には描かれない
    const paints = !contents && !(n instanceof SVGElement && n.ownerSVGElement);
    const image = paints && /url\(/i.test(cs.backgroundImage);
    const base = (paints && rgba(cs.backgroundColor)) || CLEAR;
    // グラデーションは止まりの色ごとに候補を分ける（下には地の色を敷いてから）
    const stops = paints && !image ? colorTokens(cs.backgroundImage, cs.color).map(rgba).filter(Boolean) : [];
    const bgs = stops.length ? stops.map((c) => over(c, base)) : [base];
    const r = n.getBoundingClientRect();
    v = {
      opacity: contents ? 1 : Number(cs.opacity),
      image,
      clip: paints && (cs.backgroundClip === 'text' || cs.webkitBackgroundClip === 'text'),
      bgs,
      cover: Math.min(...bgs.map((c) => c[3])),
      // sr-only は「1px の箱 ＋ overflow:hidden」。中の要素の箱は大きいままなので、ここで見る
      pinhole: !contents && (cs.overflowX !== 'visible' || cs.overflowY !== 'visible')
        && (r.width <= 1 || r.height <= 1),
    };
    layers.set(n, v);
    return v;
  };

  /* ── 見えているか ─────────────────────────────────
     見えていないものを測ると「比 1.0」「0×0 のボタン」という、ありえない誤報になる。 */
  const visible = (el) => {
    const cs = getComputedStyle(el);
    let r = el.getBoundingClientRect();
    if (cs.display === 'contents') { // 箱は 0×0 でも、中の文字は描かれている
      const range = document.createRange();
      range.selectNodeContents(el);
      r = range.getBoundingClientRect();
    }
    if (r.width <= 1 || r.height <= 1) return false; // display:none の中、sr-only の 1px
    if (r.right + window.scrollX <= 0 || r.bottom + window.scrollY <= 0) return false; // left:-9999px で外へ逃がしたもの
    if (cs.visibility !== 'visible') return false; // hidden は継承するので、祖先のぶんもここに出る
    for (let n = el; n; n = n.parentElement) {
      const v = layerOf(n);
      if (v.opacity === 0 || (n !== el && v.pinhole)) return false;
    }
    return true;
  };
  // 使えない部品は WCAG の対象外（1.4.3 の例外）。押せない部品は当たり判定も問わない
  const isDisabled = (el) => !!el.closest(':disabled, [aria-disabled="true"]');

  /* 絵文字はフォント自身の色で描かれ、CSS の color が効かない。測ると誤報になる。
     ⚠️ g を付ける。付けないと最初の 1 つしか消えず、「🎉🎉」が文字として残る。
     ⚠️ 符号位置の範囲（U+2600〜27BF など）で決めない。★ → ✓ ♪ は既定で「文字」として
        CSS の色で塗られるので、外すと見落とす。絵として描かれるのは
        Emoji_Presentation の文字と、U+FE0F で絵を指定したもの（と、その付属）だけ。 */
  const EMOJI = /[#*0-9]\u{FE0F}?\u{20E3}|\p{Extended_Pictographic}\u{FE0F}|\p{Emoji_Presentation}|\p{Emoji_Modifier}|[\u{200D}\u{FE0F}]|[\u{E0020}-\u{E007F}]/gu;
  const emojiOnly = (t) => t.replace(EMOJI, '').trim() === '';

  /* ── 見つけるための名前 ─────────────────────────── */
  const selectorOf = (el) => {
    const parts = [];
    for (let n = el; n && parts.length < 3; n = n.parentElement) {
      if (n.id) { parts.unshift('#' + CSS.escape(n.id)); break; }
      // hover:… や w-[44px] は読みにくいうえ、そのままでは CSS として通らないので使わない
      const cls = [...n.classList].filter((c) => /^-?[_a-z][\w-]*$/i.test(c)).slice(0, 2);
      let s = n.localName + cls.map((c) => '.' + c).join(''); // SVG は大文字小文字を保つ（textPath）
      const same = n.parentElement ? [...n.parentElement.children].filter((c) => c.localName === n.localName) : [];
      if (same.length > 1) s += `:nth-of-type(${same.indexOf(n) + 1})`;
      parts.unshift(s);
    }
    return parts.join(' > ');
  };
  const clean = (v) => (v == null ? '' : String(v)).replace(/\s+/g, ' ').trim();
  const labelOf = (el) => {
    const ids = clean(el.getAttribute('aria-labelledby')).split(' ').filter(Boolean);
    const by = ids.map((id) => document.getElementById(id)).filter(Boolean).map((n) => n.textContent).join(' ');
    const img = el.querySelector('img[alt]');
    const name = [el.getAttribute('aria-label'), by, el.labels && [...el.labels].map((l) => l.textContent).join(' '),
      el.textContent, el.value, el.getAttribute('title'), img && img.alt].map(clean).find(Boolean);
    return (name || '').slice(0, 40);
  };

  /* ── コントラスト ───────────────────────────────────
     文字の 1 点と、そのすぐ横の地の 1 点を、根元まで重ねて求めて比べる。
     opacity は「その要素の中身をまとめて薄くする」もの。文字だけに掛けると、
     半透明のカードが暗い地に乗っているとき地の側が白のまま残り、実際より悪い数字が出る。
     だから文字と地の両方に、その要素の高さで掛ける（ブラウザの描き方と同じ）。
     グラデーションは止まりの色ごとに組を分け、いちばん悪いものを採る。
     いちばん下に敷かれる色（キャンバス）はふつう白。ただし根元の color-scheme が暗い配色を
     選んでいれば、Chromium は rgb(18,18,18) を敷いて既定の文字を白にする（実測）。白のつもりで
     測ると、暗い配色のアプリは既定の色の文字が全部「比 1.0」の誤報になる。
     <meta name="color-scheme"> は根元が normal のときに効く。light dark は好みに従う。 */
  const CANVAS = (() => {
    let s = getComputedStyle(document.documentElement).colorScheme || 'normal';
    if (s === 'normal') s = (document.querySelector('meta[name="color-scheme"]') || {}).content || '';
    const dark = /\bdark\b/.test(s), light = /\blight\b/.test(s);
    return dark && (!light || matchMedia('(prefers-color-scheme: dark)').matches) ? [18, 18, 18, 1] : WHITE;
  })();
  const judge = (el, fg) => {
    let pairs = null, inner = 1, above = 0; // above: 内側の層が、いま見ている地をどれだけ覆っているか
    for (let n = el; n; n = n.parentElement) {
      const v = layerOf(n);
      if (v.clip) return null; // background-clip:text。文字そのものが絵で塗られている
      if (v.image && above < 0.999) return null; // 絵の地が透けて見えている。色の比では判定できない
      pairs = pairs
        ? pairs.flatMap(([t, b]) => v.bgs.map((c) => [over(fade(t, inner), c), over(fade(b, inner), c)])).slice(0, 64)
        : v.bgs.map((c) => [over(fg, c), c]);
      above = (above + (1 - above) * v.cover) * v.opacity;
      inner = v.opacity;
    }
    let worst = null;
    for (const [t, b] of pairs) {
      // いちばん下はキャンバス（どこにも地が無ければ、ブラウザはこれを敷く）
      const T = over(fade(t, inner), CANVAS), B = over(fade(b, inner), CANVAS);
      const ratio = ratioOf(T, B);
      if (!worst || ratio < worst.ratio) worst = { ratio, background: `rgb(${B.slice(0, 3).map(Math.round).join(', ')})` };
    }
    return worst;
  };

  const contrast = [];
  const seen = new Set();
  let texts = 0, imageBackgrounds = 0;
  const measureText = (el, text, cs, paint, alpha) => {
    if (/url\(/i.test(paint)) { imageBackgrounds++; return; } // SVG のグラデーション塗り。これも絵
    const c = rgba(paint);
    if (!c) return;
    const fg = fade(c, alpha);
    const w = judge(el, fg);
    if (!w) { imageBackgrounds++; return; }
    if (fg[3] === 0) return; // 透明な文字（絵で塗ってもいない）は見えていない。測ると比 1.0 の誤報
    texts++;
    const size = parseFloat(cs.fontSize);
    const bold = (Number(cs.fontWeight) || 400) >= 700;
    // WCAG の「大きな文字」は 18pt（24px）以上、または 14pt（18.66px）以上の太字
    const required = size >= 24 || (bold && size >= 18.66) ? 3 : 4.5;
    if (w.ratio + 1e-9 >= required) return;
    const selector = selectorOf(el);
    const short = text.slice(0, 40);
    const key = selector + '\n' + short;
    if (seen.has(key)) return;
    seen.add(key);
    contrast.push({
      selector, text: short, ratio: Math.round(w.ratio * 100) / 100, required,
      color: paint, background: w.background, fontSizePx: Math.round(size * 10) / 10, bold,
    });
  };

  const all = document.body ? [document.body, ...document.body.querySelectorAll('*')] : [];
  const SKIP_TAGS = new Set(['SCRIPT', 'STYLE', 'NOSCRIPT', 'TEMPLATE', 'TITLE']);
  const SVG_TEXT = new Set(['text', 'tspan', 'textPath']);
  for (const el of all) {
    if (SKIP_TAGS.has(el.tagName)) continue;
    const svg = el instanceof SVGElement;
    if (svg && !SVG_TEXT.has(el.localName)) continue; // SVG で文字を描くのは text の仲間だけ
    // 直接の子として持っている文字だけを見る（祖先の側で二重に数えない）
    let text = '';
    for (const c of el.childNodes) if (c.nodeType === 3) text += c.nodeValue;
    text = clean(text);
    if (!text || emojiOnly(text) || !visible(el) || isDisabled(el)) continue;
    const cs = getComputedStyle(el);
    /* ⚠️ SVG の文字は color ではなく fill で塗られる。color を読むと継承した別の色を測る。
       HTML の文字は -webkit-text-fill-color が color に勝つ（未指定なら color と同じ値）。 */
    if (svg) measureText(el, text, cs, cs.fill, Number(cs.fillOpacity));
    else measureText(el, text, cs, cs.webkitTextFillColor || cs.color, 1);
  }
  /* プレースホルダは要素の中身ではないので、上では拾えない。
     「ここに書いてね」という案内がいちばん薄い、という形になりやすいので別に測る。
     Tailwind の既定（#9ca3af）は白地で 2.54 しかない。 */
  for (const el of document.querySelectorAll('input[placeholder], textarea[placeholder]')) {
    const text = clean(el.getAttribute('placeholder'));
    if (!text || emojiOnly(text) || !el.matches(':placeholder-shown') || !visible(el) || isDisabled(el)) continue;
    const ps = getComputedStyle(el, '::placeholder');
    measureText(el, text, ps, ps.webkitTextFillColor || ps.color, ps.opacity === '' ? 1 : Number(ps.opacity));
  }

  /* ── タップ領域 ─────────────────────────────────── */
  const TAP = 'a[href], button, input:not([type=hidden]), select, textarea, summary, [role=button], [role=link], '
    + '[role=checkbox], [role=radio], [role=tab], [role=switch], [role=menuitem], [onclick], [tabindex]:not([tabindex="-1"])';
  /* 文の中のリンクは、行の高さに縛られて大きくできない。WCAG 2.5.8 も例外にしている。
     「文の中」とは、同じかたまりに、押せるもの以外の文字があること。
     ほかのリンクの文字は数えない（リンクだけが並んだ行は「文」ではない）。 */
  const inSentence = (el) => {
    if (!(el instanceof HTMLAnchorElement) || getComputedStyle(el).display !== 'inline') return false;
    let block = el.parentElement;
    while (block && /^(inline|contents)$/.test(getComputedStyle(block).display)) block = block.parentElement;
    if (!block) return false;
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let t; (t = walker.nextNode());) {
      if (!/\S/.test(t.nodeValue)) continue;
      const owner = t.parentElement && t.parentElement.closest(TAP);
      if (!owner || owner === block || !block.contains(owner)) return true;
    }
    return false;
  };
  const taps = [];
  let tapCount = 0;
  for (const el of document.querySelectorAll(TAP)) {
    if (!visible(el) || isDisabled(el) || inSentence(el)) continue;
    /* pointer-events: none の要素は、押しても届かない（親から受けついだものも含む）。
       2026-11-30、KAKE_Master で後ろに重ねた飾りのカードの中のボタンを数えていた。
       ⚠️ 文字のコントラストのほうでは外さない。押せなくても、見えて読まれる */
    if (getComputedStyle(el).pointerEvents === 'none') continue;
    const r = el.getBoundingClientRect();
    let w = r.width, h = r.height;
    /* 見た目は小さいまま、疑似要素で当たり判定だけ広げる形（Part I §2-9 の .tap-44）。
       箱の外へ広がるのは absolute / fixed のとき。pointer-events:none なら押しても届かない */
    for (const pe of ['::before', '::after']) {
      const ps = getComputedStyle(el, pe);
      if (ps.content === 'none' || ps.content === 'normal' || ps.display === 'none' || ps.pointerEvents === 'none') continue;
      if (ps.position !== 'absolute' && ps.position !== 'fixed') continue;
      w = Math.max(w, parseFloat(ps.width) || 0, parseFloat(ps.minWidth) || 0);
      h = Math.max(h, parseFloat(ps.height) || 0, parseFloat(ps.minHeight) || 0);
    }
    // 小さなチェックボックスでも、囲んでいる <label> のどこを押しても効く
    const label = /^(input|select|textarea)$/.test(el.localName) && el.closest('label');
    if (label) {
      const lr = label.getBoundingClientRect();
      w = Math.max(w, lr.width);
      h = Math.max(h, lr.height);
    }
    tapCount++;
    if (w < tapMin - slack || h < tapMin - slack) {
      taps.push({ selector: selectorOf(el), label: labelOf(el), width: Math.round(w * 10) / 10, height: Math.round(h * 10) / 10 });
    }
  }

  /* ── 横へのはみ出し ─────────────────────────────────
     原因の候補は「いちばん外側」だけを出す。中身まで並べると 1 つの原因が 10 行を埋め、
     2 つめの原因が見えなくなる。
     横スクロールの箱（overflow-x: auto/scroll/hidden/clip）の中は、その箱が受けとめる。
     position:fixed は画面に貼りつくだけで、ページの横幅を広げない（Chromium で実測）。
     body と html の overflow-x:hidden は数えない。画面が広がらないかわりに、はみ出した
     ぶんが切れて読めなくなるので、ここで黙らせてはいけない。 */
  const de = document.documentElement;
  const cw = de.clientWidth;
  const held = (el) => {
    for (let n = el; n && n !== document.body && n !== de; n = n.parentElement) {
      const s = getComputedStyle(n);
      if (s.position === 'fixed' || (n !== el && /^(auto|scroll|hidden|clip)$/.test(s.overflowX))) return true;
    }
    return false;
  };
  const offenders = [];
  if (de.scrollWidth > cw + 1) {
    for (const el of all) { // 文書の順＝親が子より先。外側から順に出てくる
      if (offenders.length >= 10) break;
      const r = el.getBoundingClientRect();
      if ((!r.width && !r.height) || r.right + window.scrollX <= cw + 1) continue;
      if (offenders.some((o) => o.el.contains(el)) || held(el)) continue;
      offenders.push({ el, selector: selectorOf(el), right: Math.round(r.right + window.scrollX) });
    }
  }

  return {
    // 真っ白な画面（読みこみ失敗・JS のエラーで描けていない）を見分けるための数
    textChars: document.body ? document.body.innerText.trim().length : 0,
    /* 「0 件でした」を信じないための数。何も見ていないのに 0 件、を見分ける。
       texts は比を出せたものだけ。絵の地で判定できなかったものは skipped に数える */
    checked: { taps: tapCount, texts },
    taps,
    contrast,
    skipped: { imageBackgrounds },
    overflow: {
      scrollWidth: de.scrollWidth,
      clientWidth: cw,
      offenders: offenders.map(({ selector, right }) => ({ selector, right })),
    },
  };
}
