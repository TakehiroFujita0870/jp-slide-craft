---
name: jp-slide-craft
description: >-
  日本語のビジネスPowerPoint（.pptx）を「口頭で自然に語れて、後から一人でも読める」品質で設計・制作・改善・監査するスキル。
  新規事業ピッチ、サービス紹介、経営決裁・稟議、業務マニュアル・手順書、構成図・ポジショニングマップの作成、
  好みのテンプレート初期設定、および既存資料を読み込んで「これっぽく」再現・改善する作業に使う。
---

# jp-slide-craft — 日本語ビジネスPowerPoint制作スキル

日本語のビジネス資料を、**編集可能なPowerPoint標準要素**（図形・表・グラフ・吹き出し）で一気通貫に設計・制作・監査する。

## 制作フロー（必ずこの順で進める）

### 0. 初回スタイル設定・既存資料からのスタイル再現（未設定時・要望時）
プロジェクト／作業フォルダに `style-profile.md` がまだない初回利用時、またはユーザーから **「この既存資料っぽく作りたい」「好みのテンプレートを作りたい」** と提示された場合は、[reference/onboarding.md](reference/onboarding.md) を読んで以下を実施する（すでに `style-profile.md` がある2回目以降はそれを読み込み、質問を繰り返さない）。

- **既存資料（`.pptx` / `.potx`）がある場合**:
  ```bash
  # 配色・フォント・サイズ・レイアウトを機械抽出＋代表スライドを実画像で目視
  python scripts/extract_style.py "<reference.pptx>" --json "<work_dir>/extracted_style.json"
  python scripts/render_preview.py "<reference.pptx>" "<work_dir>/ref_preview"
  # 雰囲気を引き継いだクリーンな個人用テンプレート＋プロファイルを生成（既存マスター直利用時は --use-original-master）
  python scripts/init_template.py --from-deck "<reference.pptx>" --out "<work_dir>/my-template.potx" --profile "<work_dir>/style-profile.md"
  ```
- **ゼロから好みを聞く場合**: 既存テンプレ有無・アクセント色1色・フォント・トーンの3〜4点だけを聞き、`scripts/init_template.py` でユーザー専用の `.potx` と `style-profile.md` を作業フォルダへ保存する（任せる指定なら既定の [templates/default.potx](templates/default.potx) をそのまま使う）。

### 1. 制作前のヒアリング（いきなり作らない）
新規作成や構成見直しでは、レイアウト着手前に不足点だけをまとめて1回確認する（すでに明確な点・一任された点は聞き返さない。誤字や微調整のみなら省略）。

- **相手と場面**: 誰に・何分で話すか／配布後に一人で読まれる資料か
- **残したい判断・行動**: 最後に何を決めて（または理解して）ほしいか、残したい一言は何か
- **語り方と素材**: 見出しの置き方、既存の原稿・画面・ロゴ・データ、使ってはいけない固有名詞の有無

### 2. 用途モードの選択
目的に合わせて [reference/modes.md](reference/modes.md) を読む。

| モード | 使う場面 | 核となる設計 |
| --- | --- | --- |
| **発表・ピッチ** | 新規事業、サービス構想、営業提案、成果報告 | 環境変化→定義→実物/体験→仕組み→優位性→計画の一気通貫 |
| **意思決定・決裁** | 経営判断、稟議、予算、優先順位、内製/外注比較 | 求める決定と推奨理由を冒頭に置き、同条件の評価軸と逆転条件を示す |
| **操作手順** | 業務マニュアル、検証手順、利用ガイド | 大きな実画面＋押す場所の注釈＋操作後の確認結果・失敗時の戻し方 |
| **図解・試算** | システム構成図、4象限マップ、ビジネスモデル、試算 | 主語・境界・流れの向きを厳密に描き分け、編集可能な原図を残す |

### 3. 構成・日本語コピー・ビジュアル設計
制作・改稿の前に該当するリファレンスを読む。

- **構成・引き算・ハイライト**: [reference/structure-and-copy.md](reference/structure-and-copy.md)
  - 話し出し見出し、広げて絞る引き算、並列と時系列の厳密な矢印使い分け、**価値の核心（1〜2箇所）への淡黄ハイライト**、並列列の共通見出し統合
- **日本語タイポグラフィ**: [reference/japanese-typography.md](reference/japanese-typography.md)
  - 漢字2〜3割／ひらがな7割、業界標準表記の確認、**コンポーネント内読点（`、`）排除**、タイト行間（1.14〜1.18倍）、役割別サイズ階層（0.5pt刻み）
- **ビジュアルシステム**: [reference/visual-system.md](reference/visual-system.md)
  - 純白 `#FFFFFF` 背景、**枠線の単層化（入れ子枠の解体）**、白会話吹き出し（影なし）とクリーム注釈オーバーレイ（影あり）の厳密分離、汎用ピクトグラム抑制、公式シンボルロゴの都度取得・権利遵守
- **用語の統一**: 案件・チーム固有の表記は [reference/glossary-template.md](reference/glossary-template.md) を参考にプロジェクト側へ用意して揃える

### 4. 生成と出力規律
- テンプレートは同梱の [templates/default.potx](templates/default.potx)（純白16:9・編集可能レイアウト15種）またはユーザー指定の `.potx` を土台にし、`python-pptx` 等で編集可能なネイティブPPTXを生成する。
- **納品フォルダには編集可能な `.pptx` のみを置く**（発表者ノート・PDF・画像・原稿・スクリプトを混ぜない）。
- **改訂時は別名指定がない限り `_v2`・`_v3` などのバージョン名を増やさず元ファイルを直接上書き**する。作業用の中間PPTX（`staged_*.pptx` / `draft.pptx` 等）を恒久的に残さない。

### 5. 提出前の自動監査＋実画像目視（必須）
完成を報告する前に、必ず [reference/readability-audit.md](reference/readability-audit.md) に従って2段階検証を行う。

```bash
# 1. 全スライドを実画像PNGへ出力（Windows PowerPoint COM は Untitled=-1 で最近のファイルを汚さない。Mac/Linux は LibreOffice）
python scripts/render_preview.py "<target.pptx>" "<temp_preview_dir>"

# 2. 自動監査（ノート0・純白背景・コンポーネント内読点0・11pt未満本文検出・枠線数・除外語句）
python scripts/audit_deck.py "<target.pptx>" --text-json "<temp_preview_dir>/text.json"
```

出力された全ページの `slide-XX.png` を必ず目視し、**11pt未満の極小文字・二重三重の入れ子枠・1〜数文字の孤立折り返し・要素の重なり・余白の偏り**をすべて解消してから納品する。

## 反復改善（壁打ち・追加調査）
骨格を提示した後は、事業計画・市場データ・競合・提携先など判断を左右する細部をユーザーと壁打ちしながら一次情報で裏取りし、合意した内容を即座にスライドへ反映する。
