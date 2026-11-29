# GIGAスクール Webアプリ開発・運用基準 (Workspace Rules)

`GIGAyama.github.io` と傘下の GIGAスクール Webアプリ群で、Antigravity（Gemini）と
Claude Code の双方が守る最高位の原則です。全体の設計と障害の教訓は
`GIGAyama.github.io/docs/architecture/SYSTEM_MASTER.md` にあります。

⚠️ 正本は `GIGAyama.github.io/standards/agents/rules/`。各リポジトリの `.agents/rules/` は
配布された写しなので、**直接直しても他のリポジトリには届きません。** 正本を直し、
`node tools/distribute.mjs` で配ってください。

---

## 1. アプリケーション設計原則 (Architecture Invariants)
- **外部CDN非依存・自己完結 (Zero External CDN)**:
  - 学校現場のネットワーク制限（i-FILTER等）やオフライン環境を考慮し、外部CDN（cdnjs, unpkg, Google Fonts, jsdelivr等）からのランタイム読み込みは**原則禁止**。
  - ライブラリ・アイコン・フォントはバンドルまたはローカル静的配信（自己完結）とすること。
- **Service Worker & PWA 版管理 (Cache & SW)**:
  - アプリ改修時は、必ず `sw.js` または Service Worker のキャッシュ版数を更新すること。
  - `standards/sw/` のスクリプト（`build-sw-vite.mjs` / `build-sw-static.mjs`）に準拠し、ファイル内容ハッシュから自動生成すること。
- **正本コードとの同期 (Drift Prevention)**:
  - 共通モジュール（Service Worker生成、品質ゲート、学習ログ連携 `records/` 等）を改修する場合は、**個別リポジトリを直接直さず、必ず `standards/` 配下の正本を更新**し、`distribute.mjs` を通じて配布すること。

---

## 2. 児童目線UI/UX & 教育的配慮 (Child-Centric UI/UX)
- **直感性と誤操作防止**:
  - タッチ操作に配慮したボタンサイズ（タップ領域は **48px × 48px 以上**を既定とする）。
  - ⚠️ ただし **リポジトリ側の品質ゲートが明示している数値が優先**する。
    たとえば Werewolf は GIGA Standard v4 世代で 44px を採用し、CI がその値で
    検査している。ここの数値に合わせて 44px の側を書き替えると、そのリポジトリの
    ゲートと文書の両方と食い違う。新規に作るものは 48px、既存のものは
    そのリポジトリのゲートに従うこと。
  - rem 指定のタップ領域は狭い端末で下限を割る。下限は **px の絶対値**で置くこと。
  - 直感的でコントラストの高いカラー設計（WCAG AA基準準拠）。
- **言語・可読性**:
  - 対象学年に応じた漢字選定およびルビ（`<ruby>` タグ）の適切な付与。
- **反応性・フィードバック**:
  - アニメーションやWeb Audio API等による明快な視覚・聴覚フィードバック。

---

## 3. 個人情報ゼロトラスト (Zero Tolerance for PII)
- **児童データの秘匿**:
  - 児童の氏名・出席番号・顔写真・学級名等の個人特定可能情報は一切コード・コミット・ログ・外部通信に含めない。
- **ローカル完結 (Local First)**:
  - 学習履歴やスコアデータはブラウザ内ストレージ（localStorage / IndexedDB）で完結させ、不必要な外部送信を行わない。

---

## 4. 検査と更新ログ（手順の全文は別ファイル）

- コミット・PR の前に、**そのリポジトリに在る**検査だけを、**直し終わってから**通す
  （Claude Code では、実在する検査をセッションの初めに `announce-checks.mjs` が並べる）。
- 使う人から見て何かが変わる直しは、コミットの前に `docs/CHANGELOG.md` へ 1 行足す
  （書き方は `giga-changelog` スキル。書き忘れは `remind-changelog.mjs` が 1 回止める）。
- 走らせ方・書き方の全文は `.agents/rules/gigaschool-operations.md`。
  **コミットや PR の前に、一度読むこと。**
