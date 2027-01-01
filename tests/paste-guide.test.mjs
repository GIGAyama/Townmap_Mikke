/**
 * paste-guide.test.mjs — 「貼り付けで入れる」手順に、要るファイルが全部のっているか
 *
 * 画面を分けて置くようになったあと（vendor / fonts / css / app / giga_links）、手順は
 * 「HTML で App を作る」のままだった。そのとおりに入れると、App.html が残りを
 * 読み込めず、画面が開かない。この手順を使うのは、コピーを禁じられている学校の
 * 先生だけなので、書きもれても気づきにくい。だから機械で見る。
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';

const read = (p) => readFileSync(new URL('../' + p, import.meta.url), 'utf8');

/** App.html（外枠）が読み込むファイル。説明のコメントの中にある include_ は数えない */
const included = [...read('App.html').replace(/<!--[\s\S]*?-->/g, '').matchAll(/include_\(\s*'([^']+)'\s*\)/g)].map((m) => m[1]);
const scripts = readdirSync(new URL('..', import.meta.url)).filter((f) => f.endsWith('.gs'));

const section = (text, from, to) => {
  const start = text.indexOf(from);
  assert.ok(start >= 0, `見出し「${from}」が無い`);
  const end = text.indexOf(to, start + from.length);
  assert.ok(end > start, `見出し「${to}」が無い`);
  return text.slice(start, end);
};

const GUIDES = [
  ['README.md', () => section(read('README.md'), '#### 1′. 貼り付けで入れる', '### 2. ')],
  ['docs/copy-distribution.md', () => section(read('docs/copy-distribution.md'), '## 1. テンプレートを作る', '## 2. ')],
];

test('外枠が読み込むファイルを、App.html から読み取れている', () => {
  assert.ok(included.includes('app') && included.includes('vendor'), `読み取れたのは ${included.join(', ')}`);
});

for (const [name, text] of GUIDES) {
  test(`${name} の手順に、貼り付けるファイルが全部のっている`, () => {
    const guide = text();
    const lacks = [
      ...['App', ...included].filter((n) => !guide.includes('`' + n + '`')).map((n) => n + '.html'),
      ...scripts.filter((n) => !guide.includes('`' + n + '`')),
    ];
    assert.deepEqual(lacks, [], `手順に無いファイル: ${lacks.join(', ')}`);
  });
}
