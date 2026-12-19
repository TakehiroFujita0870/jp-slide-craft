# jp-slide-craft

日本語ビジネス向け PowerPoint（`.pptx`）を **「口頭で自然に語れて、後から一人でも読める」** 品質に仕上げる、**AI非依存・自己完結型 Agent Skill** です。

Claude Code・OpenAI Codex・Gemini（Antigravity / Gemini CLI）・Cursor など、[Agent Skills](https://agentskills.io/) 対応のあらゆる生成AIから1コマンドで導入できます。

> **Japanese Business PowerPoint Craftsmanship as an Agent Skill.**
> Built for clean, native-editable `.pptx` decks: single-layer borders, Japanese kanji/hiragana balance, zero component commas, value-focused highlights, reference-deck style extraction, and automated + visual readability audits (≥11pt floor).

---

## 出力イメージ（架空題材・100%ネイティブPowerPoint図形）

<table>
  <tr>
    <td><img src="docs/showcase/example-service-overview.png" alt="サービス概要と開放4象限マップの見本" width="100%"></td>
    <td><img src="docs/showcase/example-decision-matrix.png" alt="意思決定比較とオーバーレイ注釈の見本" width="100%"></td>
  </tr>
  <tr>
    <td align="center"><sub>Before/After 対比 ＋ 枠線なし開放4象限マップ</sub></td>
    <td align="center"><sub>単層枠線 ＋ 評価マトリクス ＋ クリーム注釈オーバーレイ</sub></td>
  </tr>
</table>

---

## インストール（1コマンド導入）

```bash
npx skills add TakehiroFujita0870/jp-slide-craft
```

手動で配置する場合は、`skills/jp-slide-craft/` フォルダごと使用中のAIのスキルフォルダへコピーしてください。

| 生成AIツール | 推奨配置先 |
| --- | --- |
| 共通標準（Gemini / Antigravity / Cursor 等） | `~/.agents/skills/jp-slide-craft` |
| Claude Code | `~/.claude/skills/jp-slide-craft` |
| OpenAI Codex | `~/.codex/skills/jp-slide-craft` |

---

## AI生成スライドの「惜しい」を仕組みで解消

| よくあるAIスライドの課題 | `jp-slide-craft` の設計原則 |
| --- | --- |
| 枠線の中に枠線を入れる二重・三重の入れ子箱 | **見える枠線は最大一層**。余白・枠線なしの淡い面・細い区切り線で整理 |
| 情報詰め込みによる 8〜9pt の極小文字や孤立改行 | **本文・図中ラベル 11.0pt下限**を自動＋実画像で監査。収まらないときは引き算で解決 |
| 並列な環境変化まで矢印で結んでフロー図に見える | 矢印は **時系列・手順・受け渡し** に限定。並列と転換（「しかし」等）を厳密に分離 |
| 手段や技術名に濃い蛍光ペンが全面に掛かる | 淡い黄色（`#FFFAD8`）は **聞き手にとっての価値の核心（1〜2箇所）** に限定 |
| カードや吹き出し内に読点（`、`）が多く読みづらい | 導入・要点は自然な句読点、**コンポーネント内は読点排除＋タイト行間（1.14〜1.18倍）** |
| 会話と注釈が同じ黄色吹き出しで混ざる | **会話＝白背景・影なし** ／ **発表者注釈＝クリーム色・薄い影あり** に厳密分離 |
| 自分の会社テンプレや好みの色に合わせにくい | **初回オンボーディング＆既存 `.pptx` / `.potx` からのスタイル自動抽出**に対応 |

---

## 主な機能

1. **初回スタイル設定＆既存資料からの「これっぽく」再現**
   - 初回利用時に好みのアクセントカラー・フォント・トーンを聞いて個人用 `.potx` と `style-profile.md` を自動生成します。
   - 既存の `.pptx` / `.potx` を渡せば `extract_style.py` が配色・フォント・構成を抽出し、代表スライドの実画像目視と合わせて **雰囲気を引き継ぎつつ可読性だけを引き上げたテンプレート**（または社内マスター直利用プロファイル）を作成します。
2. **4モード自動ルーティング（1スキル完結）**
   - **発表・ピッチ**（新規事業・サービスデザイン・営業提案・成果報告）
   - **意思決定・決裁**（経営判断・稟議・予算承認・内製/外注比較）
   - **操作手順**（業務マニュアル・検証手順・利用ガイド）
   - **図解・試算**（システム構成図・エコシステム図・4象限マップ・試算）
3. **提出前の自動監査＋実画像プレビュー（OS非依存）**
   - `audit_deck.py`: 発表者ノート0件、純白背景、コンポーネント内読点0件、11.0pt未満検出、枠線密度、除外語句、はみ出し・末尾1文字折り返しを自動検査。
   - `render_preview.py`: Windows（デスクトップ PowerPoint COM を `Untitled=-1` で開き **「最近使ったファイル」を汚さず** PNG＋`text.json` 出力）／ macOS・Linux（LibreOffice＋`pdftoppm` / PyMuPDF）両対応。

---

## 動作環境（補助スクリプト利用時）

スキル本体の設計ルール・コピー基準は **依存ゼロ** で全OS・全AIから利用できます。同梱スクリプトを使う場合の要件は次のとおりです。

- **Python 3.10+**:
  ```bash
  pip install -r skills/jp-slide-craft/scripts/requirements.txt
  ```
- **プレビュー画像化**:
  - **Windows**: デスクトップ版 Microsoft PowerPoint（または LibreOffice）
  - **macOS / Linux**: LibreOffice（`soffice`）＋ Poppler（`pdftoppm`）
- **推奨フォント**: `BIZ UDPGothic`（Windows標準同梱・Google Fontsから無料取得可。`Noto Sans JP` 等へ切替可能）

---

## リポジトリ構造

```text
skills/jp-slide-craft/
├── SKILL.md                      # 入口・初回設定・ヒアリング・モード分岐
├── agents/openai.yaml            # Codex向け任意UIメタデータ
├── reference/
│   ├── onboarding.md             # 初回スタイル診断＆既存資料からの「これっぽく」再現手順
│   ├── modes.md                  # 4モード別の構成・図解プレイブック
│   ├── structure-and-copy.md     # 話し出し見出し・引き算・並列vs時系列・価値ハイライト
│   ├── japanese-typography.md    # 漢字比率・読点ルール・行間・文字サイズ階層
│   ├── visual-system.md          # 単層枠線・吹き出し分離・ロゴ権利ルール・動画/実画面
│   ├── readability-audit.md      # 11pt下限・孤立改行・実画像目視・納品フォルダ規律
│   └── glossary-template.md      # チーム／個人の用語・表記ルールひな形
├── templates/
│   └── default.potx              # 純白16:9・編集可能レイアウト15種の汎用テンプレート
├── assets/
│   └── ai-agent.svg              # MITライセンスの中立AIシンボル（自作ベクター）
└── scripts/
    ├── requirements.txt
    ├── extract_style.py          # 既存 .pptx/.potx から配色・フォント・サイズ・構成を抽出
    ├── init_template.py          # 好みや既存資料から個人用 .potx と style-profile.md を生成
    ├── audit_deck.py             # 自動品質・可読性監査（OS非依存）
    └── render_preview.py         # 全スライドPNG出力＋実測テキスト計測（Win/Mac/Linux対応）
```

## 企業・サービスロゴに関する方針

本リポジトリには他社の企業ロゴ・サービスロゴ画像を同梱していません（商標・ブランドガイドライン遵守のため）。資料内で公式ロゴが必要な場合は、利用者の環境で各社の公式ブランドページから都度取得・背景透過化し、出典と利用条件を明記したうえで案件側フォルダに配置してください（詳細は `reference/visual-system.md` を参照）。

## License

MIT License — see [LICENSE](LICENSE).
