# ai-contract-translator

Anthropic Claude API を使って英語⇔日本語の契約書を翻訳するツール群です。
PDF / Word (.docx) / テキスト (.txt) を読み込み、翻訳結果を PDF / Word / テキストの3形式で出力します。

## スクリプト一覧

| スクリプト | 翻訳方向 | 対応入力形式 |
|---|---|---|
| `translate_en2ja.py` | 英語 → 日本語 | PDF / .docx / .txt |
| `translate_ja2en.py` | 日本語 → 英語 | PDF / .docx / .txt |
| `translate_ocr_en2ja.py` | 英語 → 日本語(OCR) | PDF のみ(スキャン画像PDF対応) |
| `translate_ocr_ja2en.py` | 日本語 → 英語(OCR) | PDF のみ(スキャン画像PDF対応) |
| `review_translation.py` | 翻訳品質チェック(誤訳・翻訳漏れ検出) | PDF / .docx / .txt |

`translate_en2ja.py` / `translate_ja2en.py` はテキスト抽出可能なファイル向けです。
`translate_ocr_*.py` はPDFをそのままClaudeのvision機能に送信し、テキスト層のないスキャン画像PDFでも読み取り+翻訳を1回のAPI呼び出しで行います(ページ数・容量に応じて自動でバッチ分割)。
`review_translation.py` は原文と翻訳文を比較し、誤訳・翻訳漏れ・数値不一致などをレポート(テキスト)として出力します。スキャン画像PDFは自動でvision転写してから比較します。

使用モデルはいずれも Claude Sonnet 5.5(`claude-sonnet-5-5`)です。翻訳・転写は thinking なし、レビューは thinking ありで実行します。

## セットアップ

### 1. 依存ライブラリのインストール

```bash
uv sync
```

または

```bash
pip install -r requirements.txt
```

### 2. APIキーの設定

プロジェクト直下に `.env` ファイルを作成し、以下を記述します。

```
ANTHROPIC_API_KEY=sk-ant-...
```

## 使い方

### 翻訳(`translate_*.py`)

1. 使いたいスクリプトを開き、先頭の「★★★ 設定 ★★★」ブロックにある `INPUT_FILE` と `OUTPUT_DIR` を書き換える。

   ```python
   INPUT_FILE = "samples/sample_contract_en.pdf"   # 入力ファイルのパス
   OUTPUT_DIR = "output"                            # 出力先ディレクトリ(無ければ自動作成)
   ```

   - 相対パス・絶対パス・`~/` いずれも指定可能です。
   - ドラッグ&ドロップで貼り付けた際の引用符やエスケープ(`\ `)は自動で除去されます。

2. 実行する。

   ```bash
   python translate_en2ja.py
   ```

3. `output/` (デフォルト) に `{実行日時}_{元ファイル名}_JA.{txt,docx,pdf}` のような形式で結果が出力されます。
   - 先頭の実行日時は `20260803_214608` (YYYYMMDD_HHMMSS) 形式です。実行のたびに新しいファイルが作られ、過去の結果を上書きしません。

### 翻訳品質チェック(`review_translation.py`)

1. 先頭の「★★★ 設定 ★★★」ブロックにある `SOURCE_FILE`(原文)・`TRANSLATED_FILE`(翻訳文)・`OUTPUT_DIR` を書き換える。

   ```python
   SOURCE_FILE     = "samples/sample_contract_ja_scan.pdf"   # 原文ファイル
   TRANSLATED_FILE = "output/sample_contract_ja_scan_EN.pdf" # 翻訳後ファイル
   OUTPUT_DIR      = "output"                                # レポートの出力先
   ```

2. 実行する。

   ```bash
   python review_translation.py
   ```

3. 条番号・数値の不一致を検出する機械チェックと、Claude Sonnet 5.5による誤訳・翻訳漏れ・用語不統一などのAIレビューを行い、`output/{実行日時}_{翻訳ファイル名}_review.txt` にレポートを出力します。
   - 重要な契約書はスクリプト内の `DEFAULT_MODEL` を `claude-opus-5-5` に変更してください(精度重視)。

## ディレクトリ構成

```
.
├── translate_en2ja.py       # 英→日翻訳(テキスト抽出版)
├── translate_ja2en.py       # 日→英翻訳(テキスト抽出版)
├── translate_ocr_en2ja.py   # 英→日翻訳(OCR/vision版、PDF専用)
├── translate_ocr_ja2en.py   # 日→英翻訳(OCR/vision版、PDF専用)
├── review_translation.py    # 翻訳品質チェック(誤訳・翻訳漏れ検出)
├── common.py                # 共通処理(読み込み・分割・API呼び出し・出力)
├── test_common.py           # common.py のテスト(python -m unittest test_common)
├── samples/                 # サンプル契約書(入力例。架空の内容)
├── input/                   # 実案件の原本置き場(gitignore済み。要作成)
├── output/                  # 翻訳結果の出力先(自動生成。gitignore済み)
├── requirements.txt
└── pyproject.toml
```

### 実案件のファイルの扱い

実在の契約書を翻訳する場合は、`input/` を作成してそこに置いてください。`input/` と `output/` は `.gitignore` 済みのため、誤って GitHub にコミットされません。

```python
INPUT_FILE = "input/秘密保持契約書.pdf"
```

`*.pdf` / `*.docx` / `*.doc` / `*.txt` はどの階層に置いても `.gitignore` で除外しています(例外は `samples/sample_contract_*` と `requirements.txt` のみ)。それでも機密文書は `input/` に集約することを推奨します。

## 注意事項

- OCR版(`translate_ocr_*.py`)は各ページを画像として処理するため、テキスト版よりAPIトークン消費(料金)が多くなります。
- Anthropic APIの制約上、1リクエストあたり最大600ページ/32MBまでのため、OCR版は内部で自動バッチ分割しています(5ページずつ処理)。
- 翻訳スクリプトは Claude Sonnet 5.5 専用の設定(thinking なし、`thinking="between_tools"`)を使っています。`common.py` の `MODEL` を別のモデルに変更する場合は、`ask_claude()` の呼び出しで `thinking="adaptive"` を指定してください。
