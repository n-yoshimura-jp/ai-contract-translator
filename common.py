"""翻訳・レビュースクリプトの共通処理(読み込み・分割・API 呼び出し・出力)。"""

import base64
import io
import os
import re
import sys
import time
from pathlib import Path

import anthropic
from dotenv import load_dotenv

# .env から環境変数を読み込む(既存の環境変数が設定済みの場合はそちらを優先)
load_dotenv()

MODEL = "claude-sonnet-5-5"
MAX_TOKENS = 32000   # 1回の API 呼び出しの出力上限(課金は実際の出力分のみ)
MAX_RETRIES = 3      # API 失敗時の試行回数
MAX_BATCH_MB = 25    # PDF 1バッチの上限サイズ(API の 32MB 制限に余裕を持たせる)

# テキストファイルの文字コード候補(先に成功したものを採用するため順番が重要)
JA_ENCODINGS = ("utf-8-sig", "cp932", "euc-jp")
EN_ENCODINGS = ("utf-8-sig", "cp1252", "latin-1")


# ---------------------------------------------------------------------------
# パス
# ---------------------------------------------------------------------------
def clean_path(raw: str) -> Path:
    """引用符や、Macのドラッグ&ドロップで付くエスケープを取り除く。"""
    s = raw.strip().strip('"').strip("'")
    s = s.replace("\\ ", " ")  # 例: /Users/xx/My\ Docs/contract.pdf
    return Path(s).expanduser()  # 「~/」をホームディレクトリに展開


def input_path(raw: str, setting: str) -> Path:
    """設定値のパスを整え、ファイルが無ければ終了する。"""
    path = clean_path(raw)
    if not path.exists():
        sys.exit(
            f"エラー: ファイルが見つかりません: {path}\n"
            f"  スクリプト先頭の {setting} を実際のファイルパスに書き換えてください。"
        )
    return path


# ---------------------------------------------------------------------------
# ファイル読み込み
# ---------------------------------------------------------------------------
class ScannedPDFError(ValueError):
    """テキストを抽出できないページ(スキャン画像)を含む PDF。"""


def read_pdf(path: Path) -> str:
    import pdfplumber
    with pdfplumber.open(path) as pdf:
        pages = [page.extract_text() or "" for page in pdf.pages]

    # テキストが取れなかったページ(スキャン画像ページ)を検出する。
    # 見逃すとそのページが丸ごと翻訳漏れになるため、必ず知らせる。
    blank = [i for i, t in enumerate(pages, 1) if not t.strip()]
    if blank:
        pages_str = ", ".join(str(p) for p in blank)
        raise ScannedPDFError(
            f"このPDFには画像のページがあります(テキストを抽出できないページ: "
            f"{pages_str} / 全{len(pages)}ページ)。\n"
            "  このまま翻訳すると該当ページが翻訳漏れになります。\n"
            "  OCR版(translate_ocr_en2ja.py / translate_ocr_ja2en.py)を使用してください。"
        )
    return "\n\n".join(pages).strip()


def read_docx(path: Path) -> str:
    from docx import Document
    doc = Document(str(path))
    parts = []

    # ヘッダー(本文より前に置く)
    for section in doc.sections:
        parts.extend(_docx_container_text(section.header))

    for para in doc.paragraphs:
        parts.append(para.text)
    # 表(テーブル)内のテキストも取得
    for table in doc.tables:
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            parts.append(" | ".join(cells))

    # テキストボックス内の文字は doc.paragraphs に含まれないため個別に取得
    parts.extend(_docx_textbox_text(doc))

    # フッター(本文より後に置く)
    for section in doc.sections:
        parts.extend(_docx_container_text(section.footer))

    return "\n".join(parts).strip()


def _docx_container_text(container) -> list[str]:
    """ヘッダー/フッターの段落と表からテキストを取り出す。"""
    parts = [p.text for p in container.paragraphs]
    for table in container.tables:
        for row in table.rows:
            parts.append(" | ".join(c.text.strip() for c in row.cells))
    return [p for p in parts if p.strip()]


def _docx_textbox_text(doc) -> list[str]:
    """テキストボックス(図形)内の文字を取り出す。"""
    from docx.oxml.ns import qn

    parts = []
    for txbx in doc.element.body.iter(qn("w:txbxContent")):
        for para in txbx.iter(qn("w:p")):
            text = "".join(node.text or "" for node in para.iter(qn("w:t")))
            if text.strip():
                parts.append(text)
    return parts


def read_txt(path: Path, encodings: tuple[str, ...]) -> str:
    for enc in encodings:
        try:
            return path.read_text(encoding=enc).strip()
        except UnicodeError:
            continue
    raise ValueError(f"{path.name}: 文字コードを判別できませんでした。")


def read_source(path: Path, encodings: tuple[str, ...]) -> str:
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        return read_pdf(path)
    if suffix == ".docx":
        return read_docx(path)
    if suffix in (".txt", ".text", ".md"):
        return read_txt(path, encodings)
    raise ValueError(
        f"未対応のファイル形式です: {suffix}(PDF / .docx / .txt に対応。"
        ".doc は .docx に変換してください)"
    )


# ---------------------------------------------------------------------------
# 分割
# ---------------------------------------------------------------------------
# 文末(句点・ピリオド等の直後)で区切る。区切り文字は削らない
SENTENCE_END = re.compile(r"(?<=[。．.!?！？])(?=[^。．.!?！？])")


def split_into_chunks(text: str, max_chars: int) -> list[str]:
    """テキストを max_chars 文字以内のチャンクに分ける(長文対応)。

    行の途中では切らない。1行が長すぎる場合は文末で、1文が長すぎる場合は
    文字数で切る。チャンクを連結すると元のテキストに戻る(1文字も失わない)。
    """
    pieces = []
    for line in text.splitlines(keepends=True):
        units = [line] if len(line) <= max_chars else SENTENCE_END.split(line)
        for unit in units:
            pieces += [unit[i:i + max_chars] for i in range(0, len(unit), max_chars)]

    chunks, current = [], ""
    for piece in pieces:
        if len(current) + len(piece) > max_chars:
            chunks.append(current)
            current = ""
        current += piece
    if current:
        chunks.append(current)
    return chunks


def split_pdf(path: Path, pages_per_batch: int) -> list[bytes]:
    """PDFを指定ページ数ごとのバイト列に分割する。"""
    from pypdf import PdfReader, PdfWriter

    reader = PdfReader(str(path))
    batches = []
    for start in range(0, len(reader.pages), pages_per_batch):
        writer = PdfWriter()
        for page in reader.pages[start: start + pages_per_batch]:
            writer.add_page(page)
        buf = io.BytesIO()
        writer.write(buf)
        data = buf.getvalue()
        size_mb = len(data) / (1024 * 1024)
        if size_mb > MAX_BATCH_MB:
            sys.exit(
                f"エラー: ページ {start + 1}〜 のバッチが {size_mb:.1f}MB あり、"
                f"上限({MAX_BATCH_MB}MB)を超えます。\n"
                "  1回あたりのページ数を小さくするか、PDFの解像度を下げてください。"
            )
        batches.append(data)
    return batches


def pdf_block(data: bytes) -> dict:
    """PDF のバイト列を API に送る document ブロックにする。"""
    return {
        "type": "document",
        "source": {
            "type": "base64",
            "media_type": "application/pdf",
            "data": base64.standard_b64encode(data).decode("utf-8"),
        },
    }


# ---------------------------------------------------------------------------
# Claude API
# ---------------------------------------------------------------------------
def get_client() -> anthropic.Anthropic:
    if not os.environ.get("ANTHROPIC_API_KEY"):
        sys.exit(
            "エラー: ANTHROPIC_API_KEY が見つかりません。\n"
            "  プロジェクト直下に .env ファイルを作成し、\n"
            "  次の1行を記述してください:\n"
            "    ANTHROPIC_API_KEY=sk-ant-..."
        )
    return anthropic.Anthropic()


def ask_claude(client: anthropic.Anthropic, content, system: str | None = None, *,
               model: str = MODEL, thinking: str = "between_tools") -> str:
    """Claude を呼び出して応答テキストを返す(リトライ・拒否・出力切れの検査付き)。"""
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            # 出力が長く処理に時間がかかりうるため、ストリーミングで受信する
            with client.messages.stream(
                model=model,
                max_tokens=MAX_TOKENS,
                # 翻訳・転写は推論より忠実さが重要なので thinking を切り、
                # max_tokens を全て出力に使う(切れによる翻訳漏れを防ぐ)。
                # Sonnet 5.5 では "disabled" は400エラーになるため "between_tools"
                # (thinkingなし)を使う。"between_tools" は Sonnet 5.5 専用なので、
                # モデルを変えたら呼び出し側で thinking="adaptive" を指定する。
                thinking={"type": thinking},
                # 実測(2026-09): high と medium で出力トークンにほぼ差がないため、
                # 確実性を優先して high を使う(between_tools で使える上限)
                output_config={"effort": "high"},
                # システムプロンプトをキャッシュし、同じプロンプトで複数チャンクを
                # 訳すときの入力料金を下げる(512トークン未満は単にキャッシュされない)
                system=([{"type": "text", "text": system,
                          "cache_control": {"type": "ephemeral"}}]
                        if system else anthropic.omit),
                messages=[{"role": "user", "content": content}],
            ) as stream:
                message = stream.get_final_message()
            break
        except anthropic.AuthenticationError:
            sys.exit(
                "エラー: APIキーが無効です(401)。"
                ".env の ANTHROPIC_API_KEY を確認してください。"
            )
        # SDK の自動リトライはストリームの途中で届くエラー(overloaded 等)を
        # 再試行しないため、ここで再試行する
        except anthropic.APIError as e:
            if attempt == MAX_RETRIES:
                raise RuntimeError(f"API 呼び出しに失敗しました: {e}") from e
            wait = 2 ** attempt
            print(f"  [警告] API エラー(試行 {attempt}/{MAX_RETRIES}): {e}")
            print(f"  {wait} 秒待機してリトライします...")
            time.sleep(wait)

    if message.stop_reason == "refusal":
        # 拒否された場合は出力が空になるため、黙って続行せず停止する
        raise RuntimeError(f"モデルが応答を拒否しました: {message.stop_details}")
    if message.stop_reason == "max_tokens":
        print("  [警告] 出力が max_tokens に達しました。途中で切れている可能性が"
              "あります(1回あたりの文字数・ページ数を小さくしてください)。")
    # thinking ブロックが含まれることがあるため、text ブロックだけを取り出す
    return "".join(b.text for b in message.content if b.type == "text").strip()


# ---------------------------------------------------------------------------
# 出力(TXT / DOCX / PDF)
# ---------------------------------------------------------------------------
# 条見出し(「第1条」「第十二条」/ "Article 1")を太字・ゴシックにする
HEADING = {
    "ja": re.compile(r"^第[0-9０-９一二三四五六七八九十百]+条"),
    "en": re.compile(r"^Article\s+\d+", re.IGNORECASE),
}


def write_docx(text: str, path: Path, lang: str) -> None:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt

    doc = Document()
    style = doc.styles["Normal"]
    if lang == "ja":
        # 欧文フォントと東アジアフォントの両方を指定
        style.font.name = "Yu Mincho"
        style.font.size = Pt(10.5)
        style.element.rPr.rFonts.set(qn("w:eastAsia"), "游明朝")
    else:
        style.font.name = "Times New Roman"
        style.font.size = Pt(11)

    for line in text.split("\n"):
        line = line.rstrip()
        if HEADING[lang].match(line):
            doc.add_paragraph().add_run(line).bold = True
        else:
            doc.add_paragraph(line)
    doc.save(str(path))


def write_pdf(text: str, path: Path, lang: str) -> None:
    from xml.sax.saxutils import escape

    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

    if lang == "ja":
        # PDF内蔵の日本語CIDフォントを使う(フォントファイル不要)
        pdfmetrics.registerFont(UnicodeCIDFont("HeiseiMin-W3"))    # 明朝体(本文)
        pdfmetrics.registerFont(UnicodeCIDFont("HeiseiKakuGo-W5"))  # ゴシック体(見出し)
        body = ParagraphStyle("Body", fontName="HeiseiMin-W3", fontSize=10,
                              leading=16, wordWrap="CJK")  # 日本語の禁則処理・折り返し
        heading_font = "HeiseiKakuGo-W5"
    else:
        body = ParagraphStyle("Body", fontName="Times-Roman", fontSize=10.5, leading=15)
        heading_font = "Times-Bold"
    heading = ParagraphStyle("Heading", parent=body, fontName=heading_font,
                             spaceBefore=8, spaceAfter=4)

    story = []
    for line in text.split("\n"):
        line = line.rstrip()
        if not line:
            story.append(Spacer(1, 6))
        else:
            style = heading if HEADING[lang].match(line) else body
            story.append(Paragraph(escape(line), style))

    doc = SimpleDocTemplate(
        str(path), pagesize=A4,
        leftMargin=20 * mm, rightMargin=20 * mm,
        topMargin=20 * mm, bottomMargin=20 * mm,
    )
    doc.build(story)


def save_outputs(text: str, source: Path, output_dir: Path, lang: str) -> None:
    """翻訳結果を TXT / DOCX / PDF で保存する。lang は訳文の言語("ja" / "en")。"""
    # 実行時刻を先頭に付けて、上書きせず時系列に並ぶようにする
    stem = f"{time.strftime('%Y%m%d_%H%M%S')}_{source.stem}_{lang.upper()}"
    paths = [output_dir / f"{stem}.{ext}" for ext in ("txt", "docx", "pdf")]
    paths[0].write_text(text + "\n", encoding="utf-8")
    write_docx(text, paths[1], lang)
    write_pdf(text, paths[2], lang)

    print("\n完了しました。出力ファイル:")
    for p in paths:
        print(f"  {p.resolve()}")
