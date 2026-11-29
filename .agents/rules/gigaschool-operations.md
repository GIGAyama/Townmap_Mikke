# GIGAスクール Webアプリ — 検査と更新ログの手順

`gigaschool-standards.md`（いつも読む原則）の §4 にある 2 つの決まりの、手順の全文です。

- **Antigravity（Gemini）** は `.agents/rules/` を丸ごと読むので、こちらもいつも読む。
  hook が無いので、この文書がそのまま担保になる。
- **Claude Code** は CLAUDE.md から原則だけを取りこむ。こちらは**コミットや PR の前に読む。**
  検査の案内は `announce-checks.mjs`（SessionStart）、更新ログの書き忘れは
  `remind-changelog.mjs`（PreToolUse）が、機械でも受けもっている。

⚠️ 正本は `GIGAyama.github.io/standards/agents/rules/gigaschool-operations.md`。
各リポジトリの `.agents/rules/` にあるものは配布された写しなので、
**直接編集しても他のリポジトリには届きません。** 直すときは正本を直し、
`node tools/distribute.mjs` で配ってください。

⚠️ **なぜ 2 本に分けたか（2026-11-29）。** 全リポジトリを付けたセッションでは、
各リポジトリの CLAUDE.md とそこから取りこむルールが 44 本ぶん読みこまれ、
始まった時点で指示だけで約 25 万字あった。手順はいつも要るわけではないので、
こちらへ移した。**原則（Zero-CDN・Zero-PII・SW の版・正本同期・タップ領域・ルビ）は、
こちらへ移さないこと。** いつも読む側に無い原則は、Claude Code が知らないまま動く。

---

## 1. 検査の走らせ方（コミット・PR の前）

コミット・PR作成前に、**そのリポジトリに在るものだけ**を必ずパスさせること。
無いものを走らせて ENOENT で止まるのは「検査に通っていない」であって
「検査が無い」ではない。まず `package.json` の `scripts` を見て、在るものを走らせる。

| 何を見るか | コマンド | 在る場所 |
| --- | --- | --- |
| 単体テスト | `npm test`（無ければ `node --test`） | `scripts.test` のあるリポジトリ |
| 品質ゲート | `npm run check` | `scripts.check` のあるリポジトリ |
| SW版数整合性 | `node tools/build-sw.mjs --check` | `tools/build-sw.mjs` が `--check` を持つリポジトリのみ |
| 正本整合性 | 下記 | 全リポジトリ |

⚠️ **`--check` を持たない `build-sw.mjs` がある。** 手書きのものや、正本が古いまま
配られたものがそれで、渡しても黙って無視して **`dist/sw.js` を書き換える**。
検査のつもりが作業ツリーを変え、しかもレビューでは「検査は通った」と読まれる。
SessionStart のフック（`announce-checks.mjs`）は中身を見て、受けつけるものだけを
案内する。案内に出ていなければ、そのリポジトリでは走らせない。

⚠️ **検査は、直し終わってから走らせる。** SW の版は配信物の中身から作るので、
検査を通したあとに 1 文字直すだけで合わなくなる。手元では緑のまま、CI で初めて
赤くなる形になる。

### 正本整合性検査（check-drift）の走らせ方

⚠️ **配布先のリポジトリに `standards/` は無い。** 正本はポータル
（`GIGAyama.github.io`）だけが持つ。`node standards/check-drift.mjs` と打っても
配布先では必ず ENOENT で落ちる。

- **配布先（アプリのリポジトリ）**: ポータルを隣に置いてから、その正本を指して走らせる。

  ```bash
  node ../GIGAyama.github.io/standards/check-drift.mjs \
       --standards ../GIGAyama.github.io/standards
  ```

  CI は同じことを `.standards-src` へチェックアウトして行っている
  （`.github/workflows/*.yml` の drift ジョブ）。

- **ポータル自身**: `node standards/check-drift.mjs --standards standards`

`--standards` は必須。省くと使い方を出して exit 2 で終わる。

---

## 2. 更新ログ (Changelog)

**使う人から見て何かが変わる直しをしたら、コミットする前に
`docs/CHANGELOG.md` へ 1 行足すこと。**

```md
## 2026-08-31
- 写真の上限をなくしました
- 音が出ない端末があったのを直しました
```

- 日付の見出しは `## YYYY-MM-DD`。**この形でないと機械が拾わず、黙って消える**
- 書いたものは `giga-school.com` のトップ（更新したこと）と紹介ページ・
  使い方マニュアルに、先生と子どもが読む文としてそのまま出る
- 書き方の正本は `giga-changelog` スキル（`.claude/skills/giga-changelog/SKILL.md`）
- 検査: `node .claude/skills/giga-changelog/scripts/lint-changelog.mjs docs/CHANGELOG.md`

⚠️ **コミットの題（`feat:` / `fix:` …）を貼らないこと。** ここに書くのは
「使う人から見て何が変わったか」であって、リポジトリで何をしたかではない。
正本を配る仕組みが同じ `chore(gate)` を 42 本へ撒くので、コミットから作ると
紹介ページに「秘密の直書きの検査を入れる」が並ぶ。使う先生から見れば、
アプリは何も変わっていない。**それを分けられるのは書いた本人だけ。**

⚠️ **使う人から見て何も変わらない直し（CI・検査・道具・正本の同期）には、
書かないこと。** 書く必要が無いときに書くと、更新ログそのものが読まれなくなる。

⚠️ **あとでまとめて書かない。** 直したその場で 1 行足す。あとから書こうとすると
コミットの題を見ながら書くことになり、使う人の言葉に翻訳できなくなる。

Claude Code では `remind-changelog.mjs`（PreToolUse）が、書き忘れたまま
コミットしようとしたときに**1 回だけ**止める。止まったら、書くか、
「使う人から見て何も変わらない」と判断してもう一度同じコマンドを走らせる。
**Antigravity には hook が無いので、この節がそのまま担保になる。**
