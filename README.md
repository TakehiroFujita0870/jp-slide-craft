# jp-slide-craft

日本語ビジネス向け PowerPoint（`.pptx`）を「自分の言葉で語れて、後から一人でも読める」品質に仕上げるための、**AI非依存・自己完結型 Agent Skill** です。

Claude Code・OpenAI Codex・Gemini（Antigravity）・Cursor など、[Agent Skills](https://agentskills.io/) 対応のあらゆる生成AIから共通利用できます。

## 特徴（AI生成スライドにありがちな違和感を潰す設計）

1. **初回スタイル診断＆既存資料からの「これっぽく」再現**: 初回利用時に好みの色・フォント・トーンを聞いて個人用テンプレート（`.potx`）と `style-profile.md` を自動生成できます。さらに既存の `.pptx` / `.potx` を渡せば、配色・フォント・構成を自動抽出（`extract_style.py`）＋代表ページを目視し、雰囲気を引き継ぎながら可読性だけを引き上げて再現できます。
2. **ヒアリング起点＆話し出し見出し**: いきなり作り始めず、誰に・何の判断を残すかを確認。「〇〇は…」と口頭で話し出せる見出しと、1行で刺さるメインメッセージへ整えます。
3. **広げて絞る引き算＆単層枠線**: 二重・三重の入れ子枠を解体し、見える枠線は最大一層。余白と淡い面で整理し、並列な事実をむやみに矢印で結びません。
4. **日本語の可読性最適化**: 文化庁・記者ハンドブック水準の漢字2〜3割／ひらがな7割バランス、コンポーネント内読点（`、`）の排除、タイトな行間（1.14〜1.18倍）、価値の核心（1〜2箇所）だけに掛ける淡黄ハイライトを徹底します。
5. **PowerPointで後から直せるネイティブ出力**: 純白 `#FFFFFF` 背景・16:9 テンプレート（`templates/default.potx` またはユーザー専用 `.potx`）を土台に、標準の図形・表・グラフ・吹き出し（会話＝白・影なし／注釈オーバーレイ＝クリーム・影あり）で編集可能な `.pptx` を生成します。
6. **提出前の自動＋実画像可読性監査**: 同梱のクロスプラットフォームスクリプトで、11pt未満の極小文字・吹き出し/カード内読点・発表者ノート混入・入れ子枠・孤立改行を自動検査し、レンダリング画像を目視確認します（Windows PowerPoint COM でも `Untitled=-1` で開き「最近使ったファイル」を汚しません）。

---

## インストール（1コマンド導入）

GitHub に公開後、Agent Skills CLI で任意のAIエージェントへ導入できます。

```bash
npx skills add <your-github-username>/jp-slide-craft
```

手動で配置する場合は、`skills/jp-slide-craft/` フォルダごと使用中のAIのスキルフォルダへコピーしてください。

| 生成AIツール | 推奨配置先 |
| --- | --- |
| 共通標準（Gemini / Antigravity / Cursor 等） | `~/.agents/skills/jp-slide-craft` |
| Claude Code | `~/.claude/skills/jp-slide-craft` |
| OpenAI Codex | `~/.codex/skills/jp-slide-craft` |

---

## 対応モード（1スキル内で自動ルーティング）

| モード | 主な用途 |
| --- | --- |
| **発表・ピッチ** (`presentation`) | 新規事業ピッチ、サービスデザイン、営業提案、成果発表、構想説明 |
| **意思決定・決裁** (`decision`) | 経営判断、稟議、予算承認、方針比較、優先順位づけ |
| **操作手順・マニュアル** (`manual`) | 業務マニュアル、検証手順、オンボーディングガイド |
| **図解・試算** (`diagram`) | システム構成図、エコシステム図、4象限マップ、試算モデル（draw.io / ネイティブ図形） |

---

## 動作環境（スクリプト利用時）

スキル本体の設計ルール・ライティング基準は **依存ゼロ** で全環境・全AIから利用できます。同梱の生成・監査・プレビュー補助スクリプトを使う場合の要件は次のとおりです。

- **Python 3.10+**: `pip install -r skills/jp-slide-craft/scripts/requirements.txt`（`python-pptx`, `lxml`, `Pillow`）
- **プレビュー画像化**（いずれか）:
  - **Windows**: デスクトップ版 Microsoft PowerPoint（COM 経由、`Untitled=-1` で最近のファイルを汚さず出力）または LibreOffice
  - **macOS / Linux**: LibreOffice（`soffice`）＋ Poppler（`pdftoppm`）
- **推奨フォント**: `BIZ UDPGothic`（Windows 10/11標準同梱・Google Fonts からも無料取得可能。未導入環境では `Noto Sans JP` 等へ切替可）

---

## スキル構造（自己完結型）

```text
skills/jp-slide-craft/
├── SKILL.md                      # 入口・ワークフロー・モード分岐
├── agents/openai.yaml            # Codex向けUIメタデータ（任意）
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

本リポジトリには他社の企業ロゴ・サービスロゴ画像を同梱していません（商標・ブランドガイドライン遵守のため）。資料内で公式ロゴが必要な場合は、利用者の環境で各社の公式ブランドページから取得・背景透過化し、出典と利用条件を明記したうえで案件側フォルダに配置してください（詳細は `reference/visual-system.md` を参照）。

## License

MIT License — see [LICENSE](LICENSE).
