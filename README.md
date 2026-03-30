# claude_mcp
mcp for claude

/Users/richardhuh/Library/Application\ Support/Claude/claude_desktop_config.json

mcp_with_design.py - mcp server

テーブル ku_rag から『リチャード・ホウ』について検索して、その結果をもとに5枚のスライド構成を考えて、ryh.pptx という名前で作成して

テーブル kdb_vector から『回帰分析』について検索して、その結果をもとに5枚のスライド構成を考えて、analysis.pptx という名前で作成して

テーブル claude_ragからシステムソリューション部予算実績詳細報告書（2025年度10月度）から実績を取り出し、スライドをchart付きでpptx形式で生成して







---
name: visual-pptx
description: >
  ビジネスプレゼン向けの、視覚的に洗練されたPPTXスライドを作成するスキル。
  モダン・ミニマルデザイン、SVGアイコン、データビジュアライゼーション、アニメーション、
  日本語フォント対応が特徴。既存のpptxスキルより一段上のビジュアルクオリティを目指す。
 
  **必ずこのスキルを使うべき場面：**
  - 「視覚的なスライド」「おしゃれなプレゼン」「ビジネスデッキ」「投資家向けピッチ」など高品質なデザインを求めるとき
  - スライドにSVGアイコン・グラフ・アニメーションを含めたいとき
  - 日本語コンテンツのプレゼンテーションを作るとき
  - 「デザインにこだわった」「洗練された」「モダンな」スライドを作るとき
  通常のpptxスキルでもスライドは作れるが、デザイン品質を重視するならこちらを優先すること。
---
 
# Visual PPTX スキル
 
高品質なビジネスプレゼン向けPPTXを作成するスキル。モダン・ミニマルデザイン、SVGアイコン、チャート、アニメーションを組み合わせて視覚的に印象的なスライドを作る。
 
## クイックリファレンス
 
| タスク | 参照先 |
|--------|--------|
| デザインシステム・カラー・レイアウト | [design-system.md](references/design-system.md) |
| SVGアイコン生成 | [svg-icons.md](references/svg-icons.md) |
| アニメーション・トランジション | [animations.md](references/animations.md) |
| 技術的なpptxgenjs詳細 | `/mnt/skills/public/pptx/pptxgenjs.md` |
 
---
 
## ワークフロー概要
 
1. **デザイン決定** → カラーパレット・スタイルを選ぶ（[design-system.md](references/design-system.md)参照）
2. **スライド構成** → 各スライドのレイアウトタイプを決める
3. **コード生成** → pptxgenjs でNode.jsスクリプトを書く
4. **アイコン生成** → 必要なSVGアイコンをコードで埋め込む（[svg-icons.md](references/svg-icons.md)参照）
5. **アニメーション追加** → トランジション・要素アニメーションを設定（[animations.md](references/animations.md)参照）
6. **実行・QA** → 生成 → 画像変換 → 視覚確認 → 修正
 
---
 
## セットアップ
 
```bash
npm install -g pptxgenjs
pip install "markitdown[pptx]" --break-system-packages
```
 
変換・確認用（必要に応じて）:
```bash
# スライドを画像に変換してQA
python scripts/office/soffice.py --headless --convert-to pdf output.pptx
rm -f slide-*.jpg
pdftoppm -jpeg -r 150 output.pdf slide
ls -1 "$PWD"/slide-*.jpg
```
 
---
 
## 日本語フォント対応
 
日本語コンテンツには以下のフォントを使用する：
 
```javascript
// タイトル・見出し
fontFace: "Meiryo"        // モダン・読みやすい（推奨）
fontFace: "Yu Gothic"     // 細め・洗練された印象
fontFace: "MS Gothic"     // フォールバック
 
// 本文
fontFace: "Meiryo UI"     // UIに最適化・小サイズでも読みやすい
fontFace: "Yu Gothic UI"  // 軽め・モダン
 
// 英数字と混在する場合のベストプラクティス
// → タイトルにMeiryo Bold、本文にMeiryo UIを使い分ける
```
 
**注意**: pptxgenjsのfontFaceは表示環境（PowerPoint/LibreOffice）のフォントに依存する。
Meiryo/Yu GothicはWindows標準搭載。macOSでは「ヒラギノ角ゴシック」も使用可能。
 
---
 
## レイアウトパターン
 
各スライドに合ったレイアウトを選ぶ。単調なタイトル+箇条書きは避ける。
 
### 1. ヒーロータイトルスライド
大きな背景色 + 中央配置タイトル + サブタイトル + アクセントライン。
ダーク背景で印象的に。
 
### 2. 2カラムレイアウト
左：テキスト/説明、右：ビジュアル（アイコン・チャート・画像）。
コンテンツスライドの定番。
 
### 3. 統計カードグリッド
2×2または3×1のカード配置。大きな数字 + ラベル + アイコン。
KPI・実績紹介に最適。
 
### 4. タイムライン・プロセスフロー
横並びのステップ + 矢印またはコネクタライン。
ロードマップ・プロセス説明に。
 
### 5. チャート中心スライド
グラフを大きく配置 + 左側にインサイトテキスト。
データ訴求スライド。
 
### 6. アイコン+テキスト行
3〜4行のアイコン（小さい色付き丸内）+ 太字ヘッダー + 説明文。
特徴・メリット紹介に。
 
### 7. セクション区切りスライド
シンプルな番号 + セクションタイトル。余白多め。
章の切り替えに使う「ブレーク」スライド。
 
---
 
## デザイン原則（必ず守る）
 
- **毎スライドに視覚要素を入れる** — テキストだけのスライドは作らない
- **1スライド1メッセージ** — 伝えたいことを1つに絞る
- **余白を恐れない** — 詰め込みすぎない。モダンデザインは余白が命
- **アクセントカラーを効かせる** — メインカラー60%、サブ30%、アクセント10%
- **サンドイッチ構造** — タイトル・締めスライドはダーク背景、コンテンツはライト背景
- **タイトル下のラインを使わない** — AI感が出るので禁止。代わりに背景色や余白で分割
 
---
 
## QA（必須）
 
```bash
# テキスト確認
python -m markitdown output.pptx
 
# 画像変換して目視確認
python /mnt/skills/public/pptx/scripts/office/soffice.py --headless --convert-to pdf output.pptx
rm -f slide-*.jpg && pdftoppm -jpeg -r 150 output.pdf slide
ls -1 "$PWD"/slide-*.jpg
```
 
視覚QAチェックリスト：
- [ ] テキストがはみ出していないか
- [ ] 要素が重なっていないか
- [ ] 余白は十分か（端から0.5インチ以上）
- [ ] アイコン・テキストのコントラストは十分か
- [ ] 日本語フォントが正しく表示されているか
- [ ] 2カラムレイアウトで左テキストが折り返しすぎていないか（インサイトカードの幅は最低2.6インチ確保）
- [ ] カラーパレットが一貫しているか
 
**最低1回は修正→再確認のサイクルを行うこと。**
