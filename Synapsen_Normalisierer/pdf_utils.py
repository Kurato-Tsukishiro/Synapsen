import unicodedata
import fitz  # PyMuPDF
from enum import Enum
from pypdf import PdfReader, PdfWriter, Transformation
from pathlib import Path
import pytesseract
from PIL import Image
import io
import pandas as pd
from pytesseract import Output
import csv
import shutil
import re
import urllib.parse
import subprocess
import tempfile
import qrcode
import json

# ollamaのインポート (未導入に対応)
try:
    import ollama
except ImportError:
    ollama = None

# Playwrightのインポート (エラーハンドリング付き)
try:
    from playwright.sync_api import sync_playwright, Error as PlaywrightError
except ImportError:
    sync_playwright = None
    PlaywrightError = Exception

import logging

logger = logging.getLogger(__name__)

# ==============================================================================
# 定数定義
# ==============================================================================

CM_TO_PT: float = 72 / 2.54

# Erstellerで行う統合のレイアウトに合わせた安全な余白設定
# (単位: cm)
LAYOUT_MARGINS = {
    "A4": {
        "top": 2.2,
        "bottom": 2.8,
        "left": 1.0,
        "right": 1.0,
    },
    "A5": {"top": 2.0, "bottom": 2.5, "left": 0.8, "right": 0.8},
}

# [BookCard_ISBN_978-4-...] / [BookNote_MAG_12345-202605] 等にマッチ
_BOOK_NOTE_TAG_PATTERN = re.compile(
    r"^(BookCard|BookNote)_([A-Za-z0-9]+)_(.+)$", re.IGNORECASE
)
# 半角・全角ハイフン類および空白の除去用パターン
_CODE_STRIP_PATTERN = re.compile(r"[-‐‑‒–—―−\s]+")
# Subject内の <synapsen>...</synapsen> 抽出用パターン
_SYNAPSEN_META_PATTERN = re.compile(r"<synapsen>(.*?)</synapsen>", re.DOTALL)

# ==============================================================================


def hex_to_rgb_tuple(hex_color: str) -> tuple[float, float, float] | None:
    """
    #RRGGBB 形式の16進数カラーコードを、
    fitzが要求する (R, G, B) のタプル (各値 0.0～1.0) に変換します。
    (webclip_window.py から移植)

    Args:
        hex_color (str): 16進数カラーコード (例: "#FF0000")。

    Returns:
        tuple[float, float, float] | None:
            fitz用のRGBタプル。変換失敗時はNone。
    """
    try:
        hex_color = hex_color.lstrip("#")
        # 16進数を 0-255 の整数に変換
        r, g, b = tuple(int(hex_color[i: i + 2], 16) for i in (0, 2, 4))
        # 0-1 の浮動小数点数に変換
        return (r / 255.0, g / 255.0, b / 255.0)
    except Exception as e:
        logger.error(f"警告: 16進数カラーコード '{hex_color}' の変換に失敗: {e}")
        return None


def embed_normalization_metadata(
    pdf_path_str: str,
    extra_tags: list[str] | None = None,
    additional_metadata: dict | None = None,
) -> None:
    """
    PDFのメタデータ(Keywords)に次回以降の正規化処理でサイズ変更をスキップするフラグ
    'Synapsen:SkipNormalization' を追記し、追加タグ (extra_tags) や
    カスタムメタデータ (additional_metadata) も埋め込みます。

    Args:
        pdf_path_str (str): 対象PDFファイルのパス。
        extra_tags (list[str] | None, optional): 埋め込む追加タグのリスト。
        additional_metadata (dict | None, optional):
            Subject内の `<synapsen>...</synapsen>` にマージする辞書データ。
    """
    doc = None
    try:
        doc = fitz.open(pdf_path_str)
        current_metadata = doc.metadata
        keywords = current_metadata.get("keywords", "")

        skip_flag = "Synapsen:SkipNormalization"

        # 既存のキーワードをリスト化
        keywords_list = [k.strip() for k in keywords.split(";") if k.strip()]

        # まだ正規化スキップフラグがない場合のみ追記
        if skip_flag not in keywords_list:
            keywords_list.append(skip_flag)

        # 抽出された追加タグを結合
        if extra_tags:
            for tag in extra_tags:
                if tag not in keywords_list:
                    keywords_list.append(tag)

        new_keywords = "; ".join(keywords_list)

        # メタデータ辞書を更新して適用
        new_metadata = current_metadata.copy()
        new_metadata["keywords"] = new_keywords

        # カスタムメタデータ (<synapsen>JSON) があれば Subject にマージ
        if additional_metadata:
            current_subject = new_metadata.get("subject", "") or ""
            new_metadata["subject"] = _merge_synapsen_subject_metadata(
                current_subject, additional_metadata
            )

        doc.set_metadata(new_metadata)

        # 増分保存 (高速かつ安全)
        doc.saveIncr()

    except Exception as e:
        # メタデータ付与に失敗しても処理自体は止めない（ログのみ）
        logger.warning(
            f"Warning: Failed to embed normalization metadata to {pdf_path_str}: {e}",
            extra={"sensitive": True},
        )
    finally:
        if doc:
            doc.close()


# ==============================================================================
# BookCard / BookNote 抽出 & Synapsenメタデータマージ用ヘルパー
# ==============================================================================

def extract_book_note_info(file_name: str) -> dict[str, str] | None:
    """
    ファイル名中の角括弧 `[...]` から BookCard / BookNote 情報を抽出します。
    既存の `[タグ1, タグ2]` 形式との同居（カンマ区切り）にも対応します。

    抽出例:
        - `[BookCard_ISBN_978-4-00-000000-0]`
          -> {"type": "Card", "code_type": "ISBN", "code": "9784000000000"}
        - `[BookNote_MAG_07047-202605]`
          -> {"type": "Note", "code_type": "MAG", "code": "07047202605"}

    Args:
        file_name (str): 解析対象のファイル名（ベースネームまたはフルファイル名）。

    Returns:
        dict[str, str] | None:
            抽出に成功した場合は `{"type", "code_type", "code"}` の辞書。
            該当指定がない場合は None。
    """
    if not file_name:
        return None

    for bracket_match in re.finditer(r"\[(.*?)\]", file_name):
        # 1つの角括弧内に他タグとカンマ区切りで同居している場合も走査する
        raw_tokens = [t.strip() for t in bracket_match.group(1).split(",")]
        for token in raw_tokens:
            tag_match = _BOOK_NOTE_TAG_PATTERN.match(token)
            if not tag_match:
                continue

            prefix, raw_code_type, raw_code = tag_match.groups()
            note_type = "Card" if prefix.lower() == "bookcard" else "Note"
            code_type = raw_code_type.upper()

            # NFKC正規化後にハイフン類・空白を除去して照合用の表記揺れを吸収
            normalized_code = unicodedata.normalize("NFKC", raw_code.strip())
            cleaned_code = _CODE_STRIP_PATTERN.sub("", normalized_code)

            if not cleaned_code:
                logger.warning(
                    f"BookNoteInfoのコード部分が空のためスキップ: {token}",
                    extra={"sensitive": True},
                )
                continue

            # ISBN-10 / ISSN の末尾チェックディジット 'x' を大文字に統一
            if code_type in {"ISBN", "ISSN"}:
                cleaned_code = cleaned_code.upper()

            return {
                "type": note_type,
                "code_type": code_type,
                "code": cleaned_code,
            }

    return None


def _merge_synapsen_subject_metadata(
    current_subject: str, new_meta_info: dict
) -> str:
    """
    PDFの Subject フィールドに含まれる既存の `<synapsen>{...}</synapsen>` と
    新しいメタデータ辞書をマージし、単一の `<synapsen>` ブロックとして再構築します。

    Args:
        current_subject (str): 現在の PDF Subject 文字列。
        new_meta_info (dict): 追記・上書きするメタデータ辞書。

    Returns:
        str: 更新後の Subject 文字列。
    """
    merged_meta: dict = {}

    if current_subject:
        # 既存の <synapsen> ブロックが複数存在しても順番に読み込んで統合する
        for match in _SYNAPSEN_META_PATTERN.finditer(current_subject):
            raw_json = match.group(1).strip()
            if not raw_json:
                continue
            try:
                parsed = json.loads(raw_json)
                if isinstance(parsed, dict):
                    merged_meta.update(parsed)
            except json.JSONDecodeError as e:
                logger.warning(f"既存<synapsen>メタデータのJSON解析に失敗: {e}")

    merged_meta.update(new_meta_info)
    json_str = json.dumps(merged_meta, ensure_ascii=False)

    # 既存の <synapsen> ブロックを除去し、ユーザー本来のSubjectテキストを保持
    cleaned_subject = _SYNAPSEN_META_PATTERN.sub("", current_subject or "").strip()
    if cleaned_subject:
        return f"{cleaned_subject}\n<synapsen>{json_str}</synapsen>"
    return f"<synapsen>{json_str}</synapsen>"

# ==============================================================================


def add_metadata_to_clip(
    pdf_path_str: str,
    font_path: str,
    paper_width: float,
    paper_height: float,
    key_rect_tuple: tuple,
    index_key_to_embed: str,
    text_color: tuple | None,
    comment_to_embed: str,
    sist_string_formal: str | None = None,
    sist_string_readable: str | None = None,
    base_name: str | None = None,
    cited_keys_list: list[str] | None = None,
    refs_qr_size_pt: int = 75,
    extra_keywords: list[str] | None = None,
    additional_metadata: dict | None = None,
) -> None:
    """
    Args:
        pdf_path_str (str):
            処理対象となるPDFファイルのパス。
        font_path (str):
            メタデータ(テキスト)描画に使用するフォントファイルのパス。
        paper_width (float):
            PDFの用紙幅 (pt単位)。
        paper_height (float):
            PDFの用紙高さ (pt単位)。
        key_rect_tuple (tuple):
            1ページ目に Index Key や QRコード を描画する領域の座標 (x0, y0, x1, y1)。
        index_key_to_embed (str):
            埋め込む Index Key (分類用のキー文字列)。
        text_color (tuple | None):
            描画するテキストの色を表すRGBタプル (R, G, B)。
        comment_to_embed (str):
            最終ページに描画・埋め込むコメントテキスト。
        sist_string_formal (str | None, optional):
            最終ページに描画する SIST 02 形式の正式な書誌情報。
        sist_string_readable (str | None, optional):
            最終ページに描画する可読形式の書誌情報。
        base_name (str | None, optional):
            処理元ファイルのベースネーム。ユニークID(key)の自動抽出・生成に使用されます。
        cited_keys_list (list[str] | None, optional):
            最終ページに専用QRコードとして描画・埋め込む引用先Keyのリスト。
        refs_qr_size_pt (int, optional):
            最終ページに描画する引用Key用QRコードのサイズ (pt単位)。デフォルトは 75。
        extra_keywords (list[str] | None, optional):
            DFプロパティの `keywords` に追加するタグ等の文字列リスト。
        additional_metadata (dict | None, optional):
            "cpk"等の既存キーと競合しない、メタデータ(subject)として追加で埋め込みたい任意の辞書データ。

    Returns:
        None
    """

    # --- 埋め込む情報が何もなければ、処理をスキップ ---
    if (
        not index_key_to_embed
        and not comment_to_embed
        and not sist_string_formal
        and not cited_keys_list
        and not base_name
        and not additional_metadata
    ):
        logger.info(
            f"埋め込むメタデータがないためスキップ: {Path(pdf_path_str).name}",
            extra={"sensitive": True},
        )
        return

    doc = None
    try:
        doc = fitz.open(pdf_path_str)
        if len(doc) == 0:
            logger.error(
                f"メタデータ埋め込みスキップ: ページが存在しません {pdf_path_str}",
                extra={"sensitive": True},
            )
            return

        # === 1. メタデータ(PDFプロパティ)への埋め込み処理 ===
        # 既存のメタデータを取得
        current_metadata = doc.metadata

        # 既存のキーワードを取得
        keywords = current_metadata.get("keywords", "")

        # キーワード追加ロジック
        keywords_list = [k.strip() for k in keywords.split(";") if k.strip()]

        # 基本フラグ
        skip_flag = "DPDocType:notebook; Synapsen:SkipNormalization"
        if skip_flag not in keywords_list:
            keywords_list.append(skip_flag)

        # 追加キーワード (extra_keywords) の結合
        if extra_keywords:
            for kw in extra_keywords:
                if kw not in keywords_list:
                    keywords_list.append(kw)

        new_keywords = "; ".join(keywords_list)

        new_metadata = current_metadata.copy()
        new_metadata["keywords"] = new_keywords

        # ★ カスタムメタデータとして JSON 形式で情報を埋め込む
        # Subject(件名) や Keywords(キーワード) を汚染しすぎないよう、
        # PyMuPDFの機能を使ってカスタムキーを設定します。
        # (注: 一般的なPDFビューアでは見えませんが、Synapsenからは読み取れます)

        meta_info = {}
        if index_key_to_embed:
            meta_info["cpk"] = index_key_to_embed
        if cited_keys_list:
            meta_info["refs"] = cited_keys_list
        if comment_to_embed:
            meta_info["comment"] = comment_to_embed

        # キー生成ロジック
        auto_generated_key = ""
        if base_name:
            match = re.match(r"(\d{8})_(?:(\d{4,6})_)?(.+)", base_name, re.IGNORECASE)
            if match:
                date_str, time_val, _ = match.groups()
                time_str = time_val.ljust(6, "0") if time_val else "999999"
                key_time = time_str if time_str != "999999" else "000000"
                auto_generated_key = date_str + key_time
                meta_info["key"] = auto_generated_key

        if additional_metadata:
            meta_info.update(additional_metadata)

        if meta_info:
            # 既存の <synapsen>...</synapsen> があればJSONをマージして1つに統合する
            current_subject = new_metadata.get("subject", "") or ""
            new_metadata["subject"] = _merge_synapsen_subject_metadata(
                current_subject, meta_info
            )

        # メタデータを適用
        doc.set_metadata(new_metadata)

        key_rect = fitz.Rect(key_rect_tuple)
        font_alias = "embed_font"

        # --- 1. 1ページ目に IndexKey (QR + テキスト) を描画 ---
        if index_key_to_embed or base_name:
            page1 = doc[0]
            try:
                page1.insert_font(fontname=font_alias, fontfile=font_path)
            except Exception as e:
                logger.warning(
                    f"フォント埋め込み警告 (Page 1): {e}",
                    extra={"sensitive": True},
                )

            # ============================================================
            # A. QRコードの生成と描画 (Page 1: cpk と key のみ)
            # ============================================================
            try:
                # --- QRコードに埋め込むJSONデータを構築 (cpk と key のみ) ---
                qr_data = {"cpk": index_key_to_embed}
                if base_name and auto_generated_key:
                    qr_data["key"] = auto_generated_key

                # JSON文字列に変換
                qr_data_str = json.dumps(qr_data, ensure_ascii=False)
                # --- 構築完了 ---

                qr = qrcode.QRCode(box_size=2, border=0)
                qr.add_data(qr_data_str)
                qr.make(fit=True)
                qr_img = qr.make_image(fill_color="black", back_color="white")

                # バイト列に変換
                img_byte_arr = io.BytesIO()
                qr_img.save(img_byte_arr, format="PNG")
                img_bytes = img_byte_arr.getvalue()

                # (Page 1 QR のレイアウト計算 ... 変更なし)
                qr_size = 35
                qr_margin = 5
                qr_x = key_rect.x0 + qr_margin
                qr_y = key_rect.y0
                qr_rect = fitz.Rect(qr_x, qr_y, qr_x + qr_size, qr_y + qr_size)

                page1.insert_image(qr_rect, stream=img_bytes)

            except Exception as e:
                logger.error(
                    f"QRコード生成エラー (Page 1): {e}",
                    extra={"sensitive": True},
                )

            # ============================================================
            # B. テキストの描画 (Index Key がある場合のみ)
            # ============================================================
            # Index Key がある場合のみテキストを描画
            shape1 = page1.new_shape()
            text_rect = fitz.Rect(
                qr_rect.x1 + qr_margin, key_rect.y0, key_rect.x1, key_rect.y1
            )
            if index_key_to_embed:
                shape1.insert_textbox(
                    text_rect,
                    index_key_to_embed,
                    fontname=font_alias,
                    fontsize=10,
                    color=text_color,
                    align=0,
                )

            shape1.commit()

        # --- 2. 最終ページに コメント・書誌情報・引用QR を描画 ---
        if comment_to_embed or sist_string_formal or sist_string_readable:

            # 既存のページ数 (len(doc)) をpnoに指定し、末尾に新しい白紙ページを挿入
            page_last = doc.new_page(
                pno=len(doc), width=paper_width, height=paper_height
            )
            try:
                page_last.insert_font(fontname=font_alias, fontfile=font_path)
            except Exception as e:
                logger.warning(
                    f"フォント埋め込み警告 (Last Page): {e}",
                    extra={"sensitive": True},
                )

            shape_last = page_last.new_shape()

            # --- マージンと座標の計算 ---
            # 用紙サイズから A4/A5 を簡易判定し、適切なマージンを選択
            target_format = "A4"
            # A5幅は約420pt。500pt未満ならA5とみなす
            if paper_width < 500:
                target_format = "A5"

            margins = LAYOUT_MARGINS.get(target_format, LAYOUT_MARGINS["A4"])
            margin_left_pt = margins["left"] * CM_TO_PT
            margin_right_pt = margins["right"] * CM_TO_PT

            # 描画開始Y位置は、ヘッダー領域(key_rect)の下から + 余白
            info_rect_y_start = key_rect.y1 + 10
            info_rect_y_end = page_last.rect.height - 30
            current_y_pos = info_rect_y_start

            # X座標: 左マージン ～ 右端から右マージン分引いた位置
            x0 = margin_left_pt
            x1 = paper_width - margin_right_pt

            if sist_string_formal:
                # 書誌情報 (SIST 02)
                sist_rect = fitz.Rect(x0, current_y_pos, x1, current_y_pos + 60)
                rc_sist = shape_last.insert_textbox(
                    sist_rect,
                    f"書誌情報 (SIST 02):\n{sist_string_formal}",
                    fontname=font_alias,
                    fontsize=6,
                    align=0,
                )
                actual_sist_y1 = (
                    sist_rect.y0 + (sist_rect.height - rc_sist)
                    if rc_sist >= 0
                    else sist_rect.y1
                )
                current_y_pos = actual_sist_y1 + 10

            if sist_string_readable:
                # 書誌情報 (可読形式)
                readable_rect = fitz.Rect(x0, current_y_pos, x1, info_rect_y_end)
                rc_readable = shape_last.insert_textbox(
                    readable_rect,
                    f"書誌情報:\n{sist_string_readable}",
                    fontname=font_alias,
                    fontsize=9,
                    align=0,
                )
                actual_readable_y1 = (
                    readable_rect.y0 + (readable_rect.height - rc_readable)
                    if rc_readable >= 0
                    else readable_rect.y1
                )
                current_y_pos = actual_readable_y1 + 40
            else:
                current_y_pos = info_rect_y_start + 40

            # コメント
            comment_rect = fitz.Rect(x0, current_y_pos, x1, info_rect_y_end)
            if comment_to_embed:
                shape_last.insert_textbox(
                    comment_rect,
                    f"コメント:\n{comment_to_embed}",
                    fontname=font_alias,
                    fontsize=9,
                    align=0,
                )

            shape_last.commit()

        # 最終ページに「引用Key専用QRコード」を描画
        if cited_keys_list:
            # (page_last がまだ定義されていない場合 = コメント等が空だった場合)
            if "page_last" not in locals():
                page_last = doc.new_page(
                    pno=len(doc), width=paper_width, height=paper_height
                )

            try:
                # 1. Prepare JSON (refs only)
                qr_data_refs = {"refs": cited_keys_list}
                qr_data_str_refs = json.dumps(qr_data_refs, ensure_ascii=False)

                # 2. Generate QR image (Larger size)
                qr_refs = qrcode.QRCode(box_size=4, border=1)
                qr_refs.add_data(qr_data_str_refs)
                qr_refs.make(fit=True)
                qr_img_refs = qr_refs.make_image(fill_color="black", back_color="white")

                # 3. Get image bytes
                img_byte_arr_refs = io.BytesIO()
                qr_img_refs.save(img_byte_arr_refs, format="PNG")
                img_bytes_refs = img_byte_arr_refs.getvalue()

                # 4. Define position (Bottom-Right)
                qr_size_refs = refs_qr_size_pt  # Default: 75x75 pt (約 2.6 cm)
                margin_refs = 30  # 右下からのマージン
                qr_x_refs = page_last.rect.width - qr_size_refs - margin_refs
                qr_y_refs = page_last.rect.height - qr_size_refs - margin_refs
                qr_rect_refs = fitz.Rect(
                    qr_x_refs,
                    qr_y_refs,
                    qr_x_refs + qr_size_refs,
                    qr_y_refs + qr_size_refs,
                )

                # 5. Insert QR image
                page_last.insert_image(qr_rect_refs, stream=img_bytes_refs)
                logger.info(
                    f"引用Key専用QRコードを最終ページに埋め込みました: {Path(pdf_path_str).name}",
                    extra={"sensitive": True},
                )

            except Exception as e:
                logger.error(
                    f"最終ページの引用Key用QRコード生成エラー: {e}",
                    extra={"sensitive": True},
                )

        # 変更を上書き保存
        doc.saveIncr()

    except Exception as e:
        logger.error(
            f"Webクリップへのメタデータ埋め込み中にエラー ({pdf_path_str}): {e}",
            extra={"sensitive": True},
        )
        raise
    finally:
        if doc:
            doc.close()


def _flatten_annot_manually(page: fitz.Page, annot: fitz.Annot) -> bool:
    """
    注釈のプロパティを読み取り、PyMuPDFの描画機能でページ本体に焼き付けます。
    筆圧情報（線の強弱）は失われますが、確実に背景化できます。

    Returns:
        bool: 描画に成功し、注釈を削除した場合は True
    """
    try:
        annot_type = annot.type[0]
        rect = annot.rect

        # 色・透明度・線幅の取得 (None対策)
        colors = annot.colors if annot.colors else {}
        stroke_color = colors.get("stroke")
        fill_color = colors.get("fill")
        opacity = annot.opacity if annot.opacity is not None else 1.0

        # ボーダー情報の取得 (borderがdictでない場合やNoneの場合に対応)
        line_width = 1
        if annot.border and isinstance(annot.border, dict):
            line_width = annot.border.get("width", 1)
        elif hasattr(annot.border, "__getitem__") and len(annot.border) > 0:
            # 古いバージョン等でリストの場合
            line_width = annot.border[0]

        # --- タイプ別の描画処理 ---

        # 1. インク (手書き)
        if annot_type == fitz.PDF_ANNOT_INK:
            # vertices は「ストローク(点列)」のリスト
            if annot.vertices:
                for stroke in annot.vertices:
                    page.draw_polyline(
                        stroke,
                        color=stroke_color,
                        width=line_width,
                        stroke_opacity=opacity,
                    )

        # 2. 線
        elif annot_type == fitz.PDF_ANNOT_LINE:
            if annot.vertices and len(annot.vertices) >= 2:
                page.draw_line(
                    annot.vertices[0],
                    annot.vertices[1],
                    color=stroke_color,
                    width=line_width,
                    stroke_opacity=opacity,
                )

        # 3. 四角形 / 円
        elif annot_type == fitz.PDF_ANNOT_SQUARE:
            page.draw_rect(
                rect,
                color=stroke_color,
                fill=fill_color,
                width=line_width,
                stroke_opacity=opacity,
                fill_opacity=opacity,
            )
        elif annot_type == fitz.PDF_ANNOT_CIRCLE:
            # draw_circleは中心+半径だが、draw_ovalはRect指定で便利
            page.draw_oval(
                rect,
                color=stroke_color,
                fill=fill_color,
                width=line_width,
                stroke_opacity=opacity,
                fill_opacity=opacity,
            )

        # 4. 多角形 / 折れ線
        elif annot_type == fitz.PDF_ANNOT_POLYGON:
            if annot.vertices:
                page.draw_polygon(
                    annot.vertices,
                    color=stroke_color,
                    fill=fill_color,
                    width=line_width,
                    stroke_opacity=opacity,
                    fill_opacity=opacity,
                )
        elif annot_type == fitz.PDF_ANNOT_POLY_LINE:
            if annot.vertices:
                page.draw_polyline(
                    annot.vertices,
                    color=stroke_color,
                    width=line_width,
                    stroke_opacity=opacity,
                )

        # 5. スタンプ (画像として焼き込み)
        elif annot_type == fitz.PDF_ANNOT_STAMP:
            # 注釈の見た目をPixmapとして取得し、画像として埋め込む
            pix = annot.get_pixmap()
            page.insert_image(rect, pixmap=pix)

        # 6. フリーテキスト (テキストボックスとして焼き込み)
        elif annot_type == fitz.PDF_ANNOT_FREE_TEXT:
            text_content = annot.info.get("content", "")
            if text_content:
                # フォントサイズ取得 (0以下の場合はデフォルト設定)
                fs = annot.fontsize if annot.fontsize > 0 else 11
                # テキスト挿入 (フォントの完全再現は難しいが内容は残す)
                page.insert_textbox(
                    rect,
                    text_content,
                    color=stroke_color,
                    fontsize=fs,
                    align=fitz.TEXT_ALIGN_LEFT,
                )

        else:
            # その他の注釈はサポート外としてスキップ（削除しない）
            return False

        # 描画に成功したら、元の注釈を削除
        page.delete_annot(annot)
        return True

    except Exception as e:
        logger.warning(f"Manual flatten failed (Type {annot.type}): {e}")
        return False


def high_fidelity_flatten(
    input_path: str, output_path: str, font_path: str, flatten_ink: bool = True
) -> None:
    """
    PyMuPDFを使い、以下の処理を行います。
    1. フォーム（Widget）をテキスト化してフラット化 (常時実行)
    2. ハイライトとリンク以外の注釈（手書き等）をフラット化 (flatten_ink=Trueの場合)

    Args:
        input_path (str): 入力PDFファイルのパス。
        output_path (str): フラット化後の出力PDFファイルのパス。
        font_path (str): 埋め込むフォントファイル（.ttf, .otfなど）のパス。
        flatten_ink (bool): Trueなら手書き注釈等を背景化（筆圧消失）。Falseなら注釈のまま維持（筆圧維持）。

    Raises:
        FileNotFoundError: 指定されたフォントファイルが見つからない場合。
        Exception: PDFのオープンや保存に失敗した場合。
    """
    if not Path(font_path).is_file():
        raise FileNotFoundError(
            f"指定されたフォントファイルが見つかりません: {font_path}"
        )

    doc = None
    try:
        doc = fitz.open(input_path)
        if doc.is_encrypted:
            logger.warning(
                f"暗号化されたPDFはスキップします: {Path(input_path).name}",
                extra={"sensitive": True},
            )
            return  # 暗号化ファイルは処理せず終了

        font_name_in_pdf = "synapsen-embed-font"

        # 全ページ共通でフォント登録を試みる
        try:
            if len(doc) > 0:
                doc[0].insert_font(fontname=font_name_in_pdf, fontfile=font_path)
        except Exception:
            pass

        for page in doc:
            # --- 1. フォーム（Widget）のテキスト化 ---
            for widget in page.widgets():
                if (
                    widget.field_type
                    in (fitz.PDF_WIDGET_TYPE_TEXT, fitz.PDF_WIDGET_TYPE_COMBOBOX)
                    and widget.field_value
                ):
                    try:
                        page.insert_font(fontname=font_name_in_pdf, fontfile=font_path)
                    except Exception:
                        pass

                    page.insert_textbox(
                        widget.rect,
                        widget.field_value,
                        fontname=font_name_in_pdf,
                        fontsize=widget.text_fontsize or 10,
                        color=widget.text_color or (0, 0, 0),
                    )
                # 元のインタラクティブなウィジェットを削除
                page.delete_widget(widget)

            # --- 2. 注釈の手動フラット化 (設定依存) ---
            if flatten_ink:
                annot_list = list(page.annots())
                if annot_list:
                    for annot in annot_list:
                        # ハイライト(8) と リンク(1) は除外
                        if annot.type[0] in (
                            fitz.PDF_ANNOT_HIGHLIGHT,
                            fitz.PDF_ANNOT_LINK,
                        ):
                            continue

                        # それ以外（インク等）は手動フラット化を実行
                        _flatten_annot_manually(page, annot)

        # PDFを保存
        doc.save(output_path, garbage=4, deflate=True)

    except Exception as e:
        logger.error(
            f"フラット化処理中にエラー ({input_path}): {e}", extra={"sensitive": True}
        )
        # エラーが発生した場合も、finally で doc.close() が呼ばれる
        raise  # エラーを再送出

    finally:
        if doc:
            doc.close()


def normalize_pdf_to_papersize(
    input_path: str,
    output_path: str,
    paper_width: float,
    paper_height: float,
    target_format: str = "A4",
) -> None:
    """
    pypdfを使い、PDFの全ページを、指定された用紙サイズの中央にリサイズ・配置します。
    Erstellerのヘッダー・フッターと重ならないよう、マージンを考慮します。

    Args:
        input_path (str): 入力PDFファイルパス。
        output_path (str): 出力PDFファイルパス。
        paper_width (float): ターゲットの用紙幅 (ポイント単位)。
        paper_height (float): ターゲットの用紙高 (ポイント単位)。
        target_format (str): "A4" または "A5"。マージン決定に使用。
    """

    # --- 処理スキップ判定 ---
    skip_processing = False
    try:
        with fitz.open(input_path) as doc:
            keywords = doc.metadata.get("keywords", "")
            if keywords and "Synapsen:SkipNormalization" in keywords:
                skip_processing = True
    except Exception as e:
        logger.warning(f"メタデータ確認中にエラー: {e}", extra={"sensitive": True})

    if skip_processing:
        logger.info(
            f"正規化スキップフラグ検出: {input_path}", extra={"sensitive": True}
        )
        shutil.copy2(input_path, output_path)
        return
    # -----------------------

    # マージン設定の取得
    margins = LAYOUT_MARGINS.get(target_format.upper(), LAYOUT_MARGINS["A4"])

    # cm -> pt 変換
    m_top = margins["top"] * CM_TO_PT
    m_bottom = margins["bottom"] * CM_TO_PT

    # 左右マージン緩和の設定
    min_side_margin = 0.5 * CM_TO_PT

    reader = None
    try:
        reader = PdfReader(input_path)
        writer = PdfWriter()

        # 描画可能領域（Safe Area）の計算
        drawable_height = paper_height - m_top - m_bottom
        drawable_width_relaxed = paper_width - (min_side_margin * 2)

        for content_page in reader.pages:
            # 指定された用紙サイズの白紙ページを作成
            template_page = writer.add_blank_page(
                width=paper_width, height=paper_height
            )

            original_width = float(content_page.mediabox.width)
            original_height = float(content_page.mediabox.height)

            if original_width == 0 or original_height == 0:
                logger.warning(
                    f"Skipping empty or invalid page in {input_path}",
                    extra={"sensitive": True},
                )
                continue

            # スケーリング倍率の計算
            scale_h = drawable_height / original_height
            scale_w = drawable_width_relaxed / original_width
            scale = min(scale_w, scale_h)

            # --- 配置オフセット計算 ---

            # 横方向: センタリング
            tx = (paper_width - original_width * scale) / 2

            # 縦方向: ヘッダー直下
            ty = paper_height - m_top - (original_height * scale)

            transform = (
                Transformation().scale(sx=scale, sy=scale).translate(tx=tx, ty=ty)
            )

            template_page.merge_transformed_page(content_page, transform)

        with open(output_path, "wb") as f:
            writer.write(f)

    except Exception as e:
        logger.error(
            f"正規化処理中にエラー ({input_path}): {e}", extra={"sensitive": True}
        )
        raise


# ==============================================================================
# PDFのページ指定による部分抽出処理
# ==============================================================================


def parse_page_ranges(pages_str: str, total_pages: int) -> list[int]:
    """
    ページ指定文字列 (例: "1, 3-5") を解析し、
    0オリジンのページ番号のリストを重複なし・昇順で返します。

    Args:
        pages_str: ページ指定文字列
        total_pages: 最大ページ数

    Returns:
        list[int]: 抜き出し対象のページ番号のリスト (範囲指定は展開済み)
    """
    pages = set()
    parts = [p.strip() for p in pages_str.split(",")]  # ページ指定ワードの分割
    for part in parts:
        if not part:
            continue
        if "-" in part:  # 範囲指定の展開
            subparts = part.split("-")
            if len(subparts) == 2:
                try:
                    start = int(subparts[0].strip())
                    end = int(subparts[1].strip())
                    for i in range(start, end + 1):
                        if 1 <= i <= total_pages:
                            pages.add(i - 1)
                except ValueError:
                    pass
        else:  # 個別指定の処理
            try:
                page_num = int(part)
                if 1 <= page_num <= total_pages:
                    pages.add(page_num - 1)
            except ValueError:
                pass
    return sorted(list(pages))


def extract_pdf_pages(input_path: str, output_path: str, pages_str: str) -> bool:
    """
    PDFから指定されたページを抽出し、新しいPDFとして保存します。
    (PyMuPDF の機能を使用するため、正規化済みフラグなどのメタデータも維持されます)

    Args:
        input_path: 抽出対象のPDFのパス
        output_path: 保存先のパス
        pages_str: ページ指定文字列

    Returns:
        bool: 抽出が行われた場合は True、指定が空などで抽出不要な場合は False を返します。
    """
    if not pages_str.strip():
        return False

    doc = None
    try:
        doc = fitz.open(input_path)
        total_pages = len(doc)
        pages_to_keep = parse_page_ranges(pages_str, total_pages)

        if not pages_to_keep:
            return False  # 有効な指定がない場合

        # 抽出: 保持するページを指定してドキュメントを絞り込み
        doc.select(pages_to_keep)
        doc.save(output_path, garbage=4, deflate=True)
        return True
    except Exception as e:
        logger.error(
            f"ページ抽出中にエラー ({input_path}): {e}",
            extra={"sensitive": True},
        )
        raise
    finally:
        if doc:
            doc.close()


# ==============================================================================
# OCR処理 (Tesseract / YomiToku / Ollama)
# ==============================================================================
class OCREngineType(Enum):
    """
    OCRのエンジン
    """

    NONE = "NONE"
    tesseract = "tesseract"
    YomiToku = "YomiToku"
    Ollama = (
        "Ollama"  # コンフィグによる設定は出来ないが、ファイル名でのエンジン指定に用いる
    )

    @classmethod
    def _missing_(cls, value):
        if isinstance(value, str):
            for member in cls:
                if (
                    member.value.lower() == value.lower()
                ):  # 大文字・小文字の違いを無視する
                    return member
        return OCREngineType.NONE


def run_yomitoku_ocr(
    pdf_path: Path,
    font_path_str: str,
    should_use_existing_text: bool,
    cp_keys_re_pattern: re.Pattern,
) -> bool:
    """
    YomiTokuを使用した、OCR処理を実行します。
    OCRの結果は、正規化前の処理対象(pdf_path)に透明化テキストを埋め込みます。

    Args:
        pdf_path (Path): 正規化・OCR化実行対象のPDFのPath。
        font_path_str (str): 透明化テキストに使用するフォントのパス(str)。
        should_use_existing_text (bool):
            既存テキストの利用が可能か。
            (既存テキストを利用可能にする全体設定が有効 且つ ファイル名によるOCR強制実行個別指定が無い)
        cp_keys_re_pattern (re.Pattern):
            登録されているCommonplaceKeyのコンパイル済みの検索パターンオブジェクト

    Returns:
        bool: OCR処理が成功したか
    """
    with tempfile.TemporaryDirectory() as temp_dir:
        temp_dir_path = Path(temp_dir)
        yomitoku_cmd = [
            "yomitoku",
            str(pdf_path),
            "-o",
            str(temp_dir_path),
            "-f",
            "pdf",
            "--combine",
        ]

        if should_use_existing_text:
            has_existing_text = _check_there_existing_text(pdf_path, cp_keys_re_pattern)

            if has_existing_text:
                logger.info(
                    f"既存テキストを優先するため、YomiTokuによるOCR処理をスキップしました。: {pdf_path.name}",
                    extra={"sensitive": True},
                )
                # 既存テキストが存在した場合は『透明化テキスト埋め込み済み』とみなし、
                # 以下の[``temp_dir_path``に存在するOCR済みファイルを、``pdf_path``にコピーする処理]を行わない事で、
                # 元々存在する既存のテキスト(``pdf_path``が持つテキスト)を利用する
                return True

        try:
            # YomiTokuによるOCR処理の実行
            # CLIとして使用している為、CC BY-NC-SA 4.0(YomiToku)と、
            # AGPL-3.0(Synapsenのコード)のライセンスの衝突は回避している
            # あくまでこれはコードのライセンス衝突の回避である為、
            # Synapsen上でYomiTokuを有効にしてOCR機能を利用する場合、システムの実行・運用は商用不可となる。
            subprocess.run(
                yomitoku_cmd,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="ignore",
                check=True,
            )

            # Pathオブジェクトを使用して安全にパスを構築してログ出力
            file_name = pdf_path.name
            expected_output_path = temp_dir_path / f"_{file_name}"
            logger.info(
                f"中間OCRファイル出力 : {str(expected_output_path)}",
                extra={"sensitive": True},
            )

        except FileNotFoundError:
            logger.error(
                "YomiToku が見つかりません。\n"
                "YomiTokuによるOCR処理は YomiToku のインストールとモデルの重みファイルのダウンロードが必要です。"
            )
            return False

        except subprocess.CalledProcessError as e:
            # check=Trueにより、コマンド失敗時(戻り値が0以外)に例外が発生する
            error_text = f"YomiTokuの実行に失敗しました。標準エラー出力: {e.stderr}"
            logger.error(error_text)
            return False

        try:
            source_pdf_path = None

            # rglob での特殊文字（[]等）の誤解釈を防ぐため、
            # ディレクトリ内の全ファイルを列挙し、Pythonの文字列比較で判定する
            for temp_file_path in temp_dir_path.rglob("*"):
                if temp_file_path.is_file() and file_name in temp_file_path.name:
                    source_pdf_path = temp_file_path
                    break

            if source_pdf_path is None or not source_pdf_path.exists():
                logger.error("YomiTokuの出力ファイルが見つかりませんでした。")

                # 一時ディレクトリ内に実際にどのようなファイル・フォルダが生成されているかを全列挙してログ出力
                logger.debug(
                    f"temp_dir内の実際の構造: {[
                        str(p.relative_to(temp_dir_path)) for p in temp_dir_path.rglob("*")  # noqa: E501
                    ]}"
                )
                return False

            # 座標ズレを防ぐため、正規化(リサイズ)前の temp_flattened_pdf にテキストを移植する
            # (pdf_pathをOCR化し、source_pdf_path(source_pdf_path)に出力したテキストを、pdf_pathに戻す処理)
            ocr_transplanted = transplant_ocr_text_from_pdf(
                str(pdf_path),
                str(source_pdf_path),
                font_path_str,
            )

            if ocr_transplanted:
                logger.info(
                    f"YomiTokuによるOCR処理に成功しました: {pdf_path.name}",
                    extra={"sensitive": True},
                )

            return ocr_transplanted

        except Exception as e:
            logger.error(f"YomiTokuによるOCR処理に失敗: {e}")
            return False


def _check_there_existing_text(pdf_path: Path, cp_keys_re_pattern: re.Pattern) -> bool:
    """
    PDFが既存の透明化テキストを閾値以上有するかを判定する。
    (閾値: PDFのページ数 * 10(定数))

    Args:
        pdf_path (Path):
            正規化・OCR化実行対象のPDFのPath
        cp_keys_re_pattern (re.Pattern):
            登録されているCommonplaceKeyのコンパイル済みの検索パターンオブジェクト

    Returns:
        bool: True: 既存のテキストが存在する / False: 存在しない
    """
    has_text = False
    doc = None  # tryの前に初期化する

    try:
        doc = fitz.open(pdf_path)
        if doc.is_encrypted:
            logger.info(
                f"暗号化されたPDFはスキップ: {pdf_path.name}",
                extra={"sensitive": True},
            )
            return False  # finallyはtryの中でreturnしていても必ず呼ばれる為、早期リターンして問題ない

        page_count = doc.page_count
        if page_count == 0:
            return False

        all_text_count = 0  # 全ページの文字数
        THRESHOLD = 10  # 閾値の係数

        for page in doc:
            all_text_count += get_existing_text_length(page, cp_keys_re_pattern)

        has_text = all_text_count > (THRESHOLD * page_count)

    except Exception as e:
        logger.error(f"PDFの読み込みに失敗しました: {e}")
        has_text = False

    finally:
        if doc:
            try:
                doc.close()
            except Exception:
                pass

    return has_text


def _run_ollama_ocr(img_data: bytes, model: str, url: str) -> str:
    """
    Ollamaライブラリを使用して画像からテキストを抽出します。
    """
    if not ollama:
        logger.error(
            "ollamaパッケージがインストールされていません。OCRを実行できません。"
        )
        return ""

    try:
        # クライアントの初期化
        # config.iniで "http://localhost:11434/api/generate" と書かれていても
        # "http://localhost:11434" だけでも動くように整形します。
        host = url.split("/api/")[0]

        client = ollama.Client(host=host)

        # 画像OCRの実行
        response = client.chat(
            model=model,
            messages=[
                {
                    "role": "user",
                    "content": "この画像に書かれている文字をすべて書き起こしてください。出力は書き起こしたテキストのみにしてください。",
                    "images": [img_data],
                }
            ],
            options={
                "temperature": 0.0,
            },
        )

        if "message" in response and "content" in response["message"]:
            return response["message"]["content"].strip()
        return ""

    except Exception as e:
        logger.error(f"Ollama OCR Error: {e}")
        return ""


def get_existing_text_length(
    page: fitz.Page,
    cp_keys_re_pattern: re.Pattern,
) -> int:
    """
    CommonplaceKeyを除いた、既存テキストの文字数を取得する。

    Args:
        page (fitz.Page):
            既存テキストの文字数を取得したいページ.
        cp_keys_re_pattern (re.Pattern):
            登録されているCommonplaceKeyのコンパイル済みの検索パターンオブジェクト

    Returns:
        int: CommonplaceKeyを除いた、既存テキストの文字数
    """
    # 透明化テキストの全文を取得
    invisible_text = page.get_text("text", sort=True).strip()

    # テキストに文字コード正規化をかける
    normalized_text = unicodedata.normalize("NFKC", invisible_text)

    # テキストからcp_keyに当たる文字列を省く
    removed_text = cp_keys_re_pattern.sub("", normalized_text)

    return len(removed_text)


def embed_ocr_text_in_pdf(
    pdf_path_str: str,
    enable_ocr: bool,
    font_path: str,
    cp_keys_re_pattern: re.Pattern,
    ocr_engine: OCREngineType = OCREngineType.tesseract,
    ollama_config: dict = None,
    lang: str = "jpn+jpn_vert",
) -> None:
    """
    PDFを解析し、既存のテキストレイヤーが存在しない場合、
    OCRを実行して結果を透明テキストレイヤーとして埋め込みます。

    Args:
        pdf_path_str (str): 処理対象のPDFファイルパス（読み書きされる）。
        enable_ocr (bool): Tesseract OCR (低速) を実行するかどうか。
        font_path (str): 埋め込む日本語フォントファイルのパス。
        cp_keys_re_pattern (re.Pattern):
            登録されているCommonplaceKeyのコンパイル済みの検索パターンオブジェクト
        ocr_engine (OCREngineType): 使用するOCRエンジンの設定
        lang (str): Tesseractが使用する言語。
        ollama_config (dict): Ollamaの設定辞書。

    Raises:
        Exception: Tesseract-OCRが見つからない場合。
                   その他、ファイルの上書き保存に失敗した場合。
    """
    if not enable_ocr:
        return

    doc = None
    # 一時ファイルへの保存パスを定義
    temp_output_path = pdf_path_str + "._temp_ocr.pdf"
    OCR_FONT_NAME = "synapsen_ocr_font"

    try:
        doc = fitz.open(pdf_path_str)
        if doc.is_encrypted:
            logger.info(
                f"暗号化されたPDFはスキップ: {Path(pdf_path_str).name}",
                extra={"sensitive": True},
            )
            return

        pages_processed_count = 0

        logger.info(
            f"OCR処理開始 (Engine: {ocr_engine.value}): {Path(pdf_path_str).name}",
            extra={"sensitive": True},
        )

        for page_num, page in enumerate(doc):

            # --- 既存テキストチェック ---
            MEANINGFUL_TEXT_THRESHOLD = 10  # 既存テキスト有と判定する文字数の閾値
            has_existing_text = (
                get_existing_text_length(page, cp_keys_re_pattern)
                > MEANINGFUL_TEXT_THRESHOLD
            )

            if has_existing_text:
                logger.debug(f"Page {page_num + 1}: 既存テキストありのためスキップ")
                continue
            # --------------------------

            pages_processed_count += 1

            # ページを画像化
            pix = page.get_pixmap(dpi=300)
            img_data = pix.tobytes("png")

            try:
                try:
                    page.insert_font(fontname=OCR_FONT_NAME, fontfile=font_path)
                except Exception:
                    pass

                # === エンジン別処理 ===
                if ocr_engine == OCREngineType.Ollama:
                    # --- Ollama (Package) ---
                    if not ollama_config or not ollama_config.get("model"):
                        logger.warning("Ollama設定が不足しています。")
                        continue

                    logger.info(f"Ollama OCR実行中 (Page {page_num + 1})...")

                    extracted_text = _run_ollama_ocr(
                        img_data, ollama_config.get("model"), ollama_config.get("url")
                    )

                    if extracted_text:
                        # 座標情報がないため、ページの左上に透明テキストとして埋め込みます。
                        page.insert_text(
                            fitz.Point(10, 10),
                            extracted_text,
                            fontname=OCR_FONT_NAME,
                            fontsize=8,
                            render_mode=3,
                        )
                    else:
                        logger.warning(
                            f"Page {page_num + 1}: Ollamaからテキストが取得できませんでした。"
                        )

                elif ocr_engine == OCREngineType.YomiToku:
                    # YomiTokuによるOCR化は、正規化の前で行っている為、ここでは実行しない。
                    # ocr_engineが"YomiToku"の場合、この関数の呼び出しは、呼び出し元でガード句によりブロックされている、
                    # その為呼ばれる事はないが、それを明記する為に分岐として記載。
                    pass

                elif ocr_engine == OCREngineType.tesseract:
                    # --- Tesseract ---
                    img = Image.open(io.BytesIO(img_data))
                    logger.info(f"Tesseract OCR実行中 (Page {page_num + 1})...")
                    tsv_data = pytesseract.image_to_data(
                        img, lang=lang, output_type=Output.STRING
                    )

                    if not tsv_data or len(tsv_data.strip()) == 0:
                        continue

                    df = pd.read_csv(
                        io.StringIO(tsv_data),
                        sep="\t",
                        quoting=csv.QUOTE_NONE,
                        on_bad_lines="skip",
                    )
                    df = df.dropna(subset=["conf", "text"])
                    df = df[df["conf"] > 30]

                    if df.empty:
                        continue

                    dpi_scale = 72 / 300
                    for _, row in df.iterrows():
                        x0, y0, w, h = (
                            row["left"],
                            row["top"],
                            row["width"],
                            row["height"],
                        )
                        rect = fitz.Rect(
                            x0 * dpi_scale,
                            y0 * dpi_scale,
                            (x0 + w) * dpi_scale,
                            (y0 + h) * dpi_scale,
                        )
                        fs = max(h * dpi_scale * 0.8, 6.0)

                        page.insert_text(
                            rect.bottom_left,
                            str(row["text"]),
                            fontname=OCR_FONT_NAME,
                            fontsize=fs,
                            render_mode=3,
                            rotate=0,
                        )

                else:
                    logger.error(
                        f"OCRの処理を行うエンジンの指定が不正です。 ({ocr_engine.value})"
                    )

            except Exception as e_page:
                logger.error(f"Page {page_num + 1} 処理エラー: {e_page}")
                continue

        # タグ付け (Ollamaのみ)
        if ocr_engine == OCREngineType.Ollama and pages_processed_count > 0:
            current_metadata = doc.metadata
            keywords = current_metadata.get("keywords", "")
            ocr_tag = "Synapsen:OCR_Method=Ollama"

            if ocr_tag not in keywords:
                new_keywords = f"{keywords}; {ocr_tag}" if keywords else ocr_tag
                new_metadata = current_metadata.copy()
                new_metadata["keywords"] = new_keywords
                doc.set_metadata(new_metadata)

        # 処理が行われた場合のみ保存
        if pages_processed_count > 0:
            doc.save(
                temp_output_path,
                garbage=4,
                deflate=True,
                encryption=fitz.PDF_ENCRYPT_NONE,
            )
            doc.close()
            doc = None

            # 元ファイルへの上書き (Windowsではclose後に移動必須)
            shutil.move(temp_output_path, pdf_path_str)
            logger.info(
                f"OCR完了・上書き保存: {Path(pdf_path_str).name}",
                extra={"sensitive": True},
            )
        else:
            logger.info("OCR対象ページがなかったため、保存をスキップしました。")
            doc.close()
            doc = None  # ★重要

    except Exception as e:
        logger.error(
            f"OCR処理全体エラー ({pdf_path_str}): {e}",
            extra={"sensitive": True},
        )

        if Path(temp_output_path).is_file():
            try:
                Path(temp_output_path).unlink()
            except Exception:
                pass
        raise

    finally:
        # docが None でない（＝まだ閉じられていない）場合のみ閉じる
        if doc:
            try:
                doc.close()
            except Exception:
                pass  # 万が一の閉鎖エラーは無視

    # 12. 正常終了した場合のみ、ファイルのリネーム（上書き）
    if Path(temp_output_path).is_file():
        try:
            shutil.move(temp_output_path, pdf_path_str)
            logger.info(
                f"元ファイルに上書き完了: {Path(pdf_path_str).name}",
                extra={"sensitive": True},
            )
        except Exception as e_move:
            logger.error(
                f"PDFファイルの上書き保存に失敗 ({pdf_path_str}): {e_move}",
                extra={"sensitive": True},
            )
            if Path(temp_output_path).is_file():
                try:
                    Path(temp_output_path).unlink()
                except Exception:
                    pass
            raise Exception(f"OCR後のPDFファイル上書きに失敗: {e_move}")


def transplant_ocr_text_from_pdf(
    target_pdf_path: str, source_pdf_path: str, font_path: str
) -> bool:
    """
    source_pdf_path (OCR処理済みのPDF等) からテキストと座標情報を抽出し、
    target_pdf_path (透明テキストの統合先となるPDF) に透明テキストレイヤーとして埋め込みます。

    ※ターゲットPDFが正規化前・正規化後のどちらであっても対応可能です。

    Args:
        target_pdf_path (str): 透明テキストの統合先となるPDFのパス。
        source_pdf_path (str): 統合する、透明テキストを有するPDFのパス。
        font_path (str): 埋め込む透明化テキストに使用するフォントのパス。

    Returns:
        bool: 埋め込みが成功したかの真偽値。
    """
    doc_src = None
    doc_tgt = None
    OCR_FONT_NAME = "synapsen_ocr_font"
    temp_output_path = target_pdf_path + "._temp_transplant.pdf"

    try:
        doc_src = fitz.open(source_pdf_path)
        doc_tgt = fitz.open(target_pdf_path)

        pages_processed = 0
        for i in range(min(len(doc_src), len(doc_tgt))):
            page_src = doc_src[i]
            page_tgt = doc_tgt[i]

            # --- ページサイズからスケーリング比率を計算 ---
            src_rect = page_src.rect
            tgt_rect = page_tgt.rect

            # ゼロ除算を防止
            if src_rect.width == 0 or src_rect.height == 0:
                continue

            scale_x = tgt_rect.width / src_rect.width
            scale_y = tgt_rect.height / src_rect.height

            text_dict = page_src.get_text("dict")
            if not text_dict or "blocks" not in text_dict:
                continue

            try:
                page_tgt.insert_font(fontname=OCR_FONT_NAME, fontfile=font_path)
            except Exception:
                pass

            blocks = text_dict["blocks"]
            for b in blocks:
                if b.get("type") == 0:  # text block
                    for line in b.get("lines", []):
                        for span in line.get("spans", []):
                            text = span.get("text", "").strip()
                            if not text:
                                continue

                            origin = span.get("origin")
                            fs = span.get("size")
                            if origin and fs:
                                # --- 座標とフォントサイズをターゲットPDFのスケールに合わせる ---
                                # PDFの左上座標(x0, y0)が0ではない場合(クロップ等)を考慮しオフセットを加味する
                                scaled_x = (
                                    tgt_rect.x0 + (origin[0] - src_rect.x0) * scale_x
                                )
                                scaled_y = (
                                    tgt_rect.y0 + (origin[1] - src_rect.y0) * scale_y
                                )
                                point = fitz.Point(scaled_x, scaled_y)

                                # フォントサイズは通常、縦方向のスケールに合わせる
                                scaled_fs = fs * scale_y

                                page_tgt.insert_text(
                                    point,
                                    text,
                                    fontname=OCR_FONT_NAME,
                                    fontsize=scaled_fs,
                                    render_mode=3,  # 3 = 透明テキスト
                                    rotate=0,
                                )
            pages_processed += 1

        if pages_processed > 0:
            doc_tgt.save(temp_output_path, garbage=4, deflate=True)
            doc_tgt.close()
            doc_tgt = None
            shutil.move(temp_output_path, target_pdf_path)
            return True

        return False

    except Exception as e:
        logger.error(f"OCRテキスト移植エラー: {e}")
        if Path(temp_output_path).is_file():
            try:
                Path(temp_output_path).unlink()
            except Exception:
                pass
        return False
    finally:
        if doc_src:
            doc_src.close()
        if doc_tgt:
            try:
                doc_tgt.close()
            except Exception:
                pass


# ==============================================================================
# 画像 -> PDF 変換関数
# ==============================================================================


def convert_image_to_pdf(image_path: Path, output_pdf_path: Path) -> None:
    """
    単一の画像ファイル（png, jpgなど）を1ページのPDFに変換します。
    PyMuPDF (fitz) を使用します。

    Args:
        image_path (Path): 入力画像ファイルのパス。
        output_pdf_path (Path): 出力先PDFファイルのパス。

    Raises:
        Exception: 変換プロセス中にエラーが発生した場合。
    """
    img_doc = None
    pdf_doc = None
    try:
        img_doc = fitz.open(image_path)
        # 画像をPDFのバイトデータに変換
        pdf_bytes = img_doc.convert_to_pdf()
        if not pdf_bytes:
            raise Exception("画像からPDFへの変換に失敗しました。")

        # 新しいPDFドキュメントをバイトデータから作成
        pdf_doc = fitz.open("pdf", pdf_bytes)
        pdf_doc.save(str(output_pdf_path))

    except Exception as e:
        logger.error(
            f"{image_path.name} のPDF変換に失敗しました。 {e}",
            extra={"sensitive": True},
        )
        raise
    finally:
        if img_doc:
            img_doc.close()
        if pdf_doc:
            pdf_doc.close()


def convert_pil_image_to_pdf(pil_image: Image.Image, output_pdf_path: Path) -> None:
    """
    Pillow (PIL) の Image オブジェクトを1ページのPDFに変換します。
    （クリップボードからの画像貼り付け用）

    Args:
        pil_image (Image.Image): Pillow イメージオブジェクト。
        output_pdf_path (Path): 出力先PDFファイルのパス。

    Raises:
        Exception: 変換プロセス中にエラーが発生した場合。
    """
    pdf_doc = None
    img_bytes_io = None
    img_doc = None

    try:
        # 1. PillowイメージをPNG形式でメモリ上のバイトデータに変換
        img_bytes_io = io.BytesIO()
        if pil_image.mode == "RGBA":
            pil_image = pil_image.convert("RGB")  # 透過情報を除去

        pil_image.save(img_bytes_io, format="PNG")
        img_bytes = img_bytes_io.getvalue()

        # 2. メモリ上のPNGデータをfitzオブジェクトとして開く
        img_doc = fitz.open("png", img_bytes)

        # 3. 画像をPDFのバイトデータに変換
        pdf_bytes = img_doc.convert_to_pdf()
        if not pdf_bytes:
            raise Exception("画像(PIL)からPDFへの変換に失敗しました。")

        # 4. 新しいPDFドキュメントをバイトデータから作成・保存
        pdf_doc = fitz.open("pdf", pdf_bytes)
        pdf_doc.save(str(output_pdf_path))

    except Exception as e:
        logger.error(
            f"クリップボード画像のPDF変換に失敗しました。 {e}",
            extra={"sensitive": True},
        )
        raise
    finally:
        if img_bytes_io:
            img_bytes_io.close()
        if img_doc:
            img_doc.close()
        if pdf_doc:
            pdf_doc.close()


# ==============================================================================
# Markdown(他) -> PDF 変換関数
# ==============================================================================
# マッピング辞書を定義
PANDOC_INPUT_FORMATS = {
    ".md": "gfm",
    ".txt": "plain",
    ".rtf": "rtf",
    ".docx": "docx",
    ".odt": "odt",
}


def preprocess_markdown_page_breaks(markdown_text: str) -> str:
    """
    マークダウンテキストに改ページ用のスタイルとタグを適用します。
    付箋機能の構成 (# {title} -> # [内容]) を考慮し、意図しない改ページを防ぎます。

    Args:
        markdown_text (str): 変換元のマークダウンテキスト

    Returns:
        str: 改ページ処理用のCSSおよびHTMLタグが適用されたマークダウンテキスト
    """
    # 1. 独自タグ <!-- BP --> を改ページ用のdiv要素に置換
    # (^|\n) を用いて、テキストの先頭または改行の直後にある場合のみマッチさせます。
    # これにより、文中にインラインで記述された解説用の <!-- BP --> が誤って改ページされるのを防ぎます。
    # \n* で元の改行を吸収し、明示的に \n\n を挿入してMarkdownパーサーの誤認も防ぎます。
    processed_text = re.sub(
        r"(^|\n)([ \t]*)<!--\s*BP\s*-->\s*\n*",
        r'\1\2<div class="page-break"></div>\n\n',
        markdown_text,
        flags=re.IGNORECASE,
    )

    # 2. 付箋の「# [内容]」に対する改ページ無効化
    processed_text = re.sub(
        r"^#\s+\[内容\]\s*\n*",
        r'<h1 class="no-page-break">[内容]</h1>\n\n',
        processed_text,
        flags=re.MULTILINE,
    )

    # 3. 見出し1 (#) の改ページ制御と、独自クラス用のCSS定義
    css_injection = """
<style>
    /* 見出しレベル1の直前で改ページ */
    h1 {
        page-break-before: always;
        break-before: page;
    }
    /* ただし、ドキュメント内で最初の見出しレベル1の場合は改ページを無効化 */
    h1:first-of-type {
        page-break-before: avoid;
        break-before: auto;
    }

    /* 付箋機能での「# [内容]」自身の改ページを強制無効化 */
    h1.no-page-break {
        page-break-before: avoid !important;
        break-before: auto !important;
    }

    /* 「# [内容]」の直後に見出しレベル1が来た場合、連鎖的な改ページを無効化 */
    h1.no-page-break + h1 {
        page-break-before: avoid !important;
        break-before: auto !important;
    }

    /* 独自タグ <!-- BP --> 用の改ページクラス */
    .page-break {
        page-break-before: always;
        break-before: page;
    }
</style>
"""
    # 処理したテキストの末尾にCSSを追加して返す
    return processed_text + "\n" + css_injection


def resolve_markdown_image_paths(markdown_text: str, base_dir: Path) -> str:
    """
    Markdownテキスト内の相対パスで指定された画像リンクを絶対パスに変換する。

    Pandocの読み込みエラーを防ぐため、パーセントエンコーディングを解除した
    プレーンなPOSIXパス(スラッシュ区切り)を使用します。

    Args:
        markdown_text (str): 元のMarkdownテキスト
        base_dir (Path): 相対パスの基準となるディレクトリ

    Returns:
        str: 画像パスが解決されたMarkdownテキスト
    """

    def replacer_md(match: re.Match) -> str:
        alt_text = match.group(1)
        img_path = match.group(2)

        # 既に絶対URL(http, https, data等)の場合はスキップ
        if re.match(r"^(http|https|data):", img_path, re.IGNORECASE):
            return match.group(0)

        # URLエンコードされている可能性を考慮しデコード
        decoded_path = urllib.parse.unquote(img_path)

        # 'file://' プレフィックスがあれば除去してローカルパスとして扱う
        if decoded_path.lower().startswith("file://"):
            parsed_path = decoded_path[7:]
            # Windowsの絶対パス (/C:/...) の先頭スラッシュを除去
            if (
                parsed_path.startswith("/")
                and len(parsed_path) > 2
                and parsed_path[2] == ":"
            ):
                parsed_path = parsed_path[1:]
            path_obj = Path(parsed_path)
        else:
            path_obj = Path(decoded_path)

        # 絶対パス化
        if path_obj.is_absolute():
            absolute_path = path_obj.resolve()
        else:
            absolute_path = (base_dir / path_obj).resolve()

        # posix形式（スラッシュ区切り）の絶対パスを取得。
        # Pandocのパースエラーを防ぐため、パーセントエンコーディングは行わない
        posix_path = absolute_path.as_posix()

        # パスに空白が含まれる場合は、Pandocが正しく解釈できるよう山括弧で囲む
        if " " in posix_path:
            return f"![{alt_text}](<{posix_path}>)"
        else:
            return f"![{alt_text}]({posix_path})"

    def replacer_html(match: re.Match) -> str:
        prefix = match.group(1)
        img_path = match.group(2)
        suffix = match.group(3)

        if re.match(r"^(http|https|data):", img_path, re.IGNORECASE):
            return match.group(0)

        decoded_path = urllib.parse.unquote(img_path)

        if decoded_path.lower().startswith("file://"):
            parsed_path = decoded_path[7:]
            if (
                parsed_path.startswith("/")
                and len(parsed_path) > 2
                and parsed_path[2] == ":"
            ):
                parsed_path = parsed_path[1:]
            path_obj = Path(parsed_path)
        else:
            path_obj = Path(decoded_path)

        if path_obj.is_absolute():
            absolute_path = path_obj.resolve()
        else:
            absolute_path = (base_dir / path_obj).resolve()

        posix_path = absolute_path.as_posix()

        # HTMLのsrc属性はクォーテーションで囲まれているため、空白があっても安全
        return f"{prefix}file:///{posix_path}{suffix}"

    # 1. Markdownの画像構文: ![alt](path) にマッチ
    md_pattern = r"!\[([^\]]*)\]\(([^)]+)\)"
    resolved_text = re.sub(md_pattern, replacer_md, markdown_text)

    # 2. HTMLの画像タグ: <img src="path"> にマッチ
    html_pattern = r'(<img[^>]+src=[\'"])([^"\']+)([\'"][^>]*>)'
    resolved_text = re.sub(html_pattern, replacer_html, resolved_text)

    return resolved_text


def convert_document_to_pdf(
    input_path: Path,
    output_pdf_path: Path,
    paper_size_str: str = "A4",
    pdf_margins: dict = None,
) -> None:
    """
    Pandoc (MD, TXT, DOCX等) と Playwright (HTML->PDF) を使用して ドキュメント を PDF に変換します。
    Pandoc と Playwright (chromium) がインストールされている必要があります。
    変換前に <details> を <details open> に置換します。
    又、CSSリセットを適用し、Playwright生成時の余白を排除します。

    Args:
        input_path (Path): 入力ファイルのパス。
        output_pdf_path (Path): 出力先PDFファイルのパス。
        paper_size_str (str): "A4" または "A5"。
        pdf_margins (dict, optional): Playwrightのpage.pdfに渡すマージン設定。
                                      Noneの場合はデフォルト(上下左右0)を使用。
    """

    # 一時ファイル用のパスを定義
    temp_modified_content_path = output_pdf_path.with_suffix(".temp.modified")
    temp_html_path = output_pdf_path.with_suffix(".temp.html")

    file_suffix = input_path.suffix.lower()

    # デフォルトマージンの設定 (Playwright用)
    if pdf_margins is None:
        pdf_margins = {"top": "0", "bottom": "0", "left": "0", "right": "0"}

    # --- ステップ 1: 前処理 (フォーマットごとに行う) ---
    try:
        with open(input_path, "r", encoding="utf-8") as f:
            content = f.read()

        # Markdownの場合のみ特殊処理
        if file_suffix == ".md":
            # 1. <details> を <details open> に置換
            modified_content = re.sub(
                r"<details(?![^>]*\bopen\b)",
                "<details open",
                content,
                flags=re.IGNORECASE,
            )

            # 手動レイアウト用の「<br>直後の全角スペース」は、自動レイアウト(Grid)の邪魔になるため削除。
            modified_content = re.sub(
                r"(<br\s*/?>)\s*[　]+", r"\1", modified_content, flags=re.IGNORECASE
            )

            # --- 台本形式(定義リスト)への変換 ---
            # Pandocの解釈に頼らず、正規表現で「話者\n: セリフ」のパターンを検出し、
            # 直接HTMLの定義リストタグに変換します。
            # パターン: 行頭の文字列(話者) -> 改行 -> : で始まる行(セリフ)
            def dialogue_replacer(match):
                speaker = match.group(1).strip()
                speech = match.group(2).strip()
                return (
                    f'<dl class="dialogue-row"><dt>{speaker}</dt><dd>{speech}</dd></dl>'
                )

            # マルチラインモードで検索・置換
            modified_content = re.sub(
                r"^([^\n#<]+?)\n:\s+(.+)$",
                dialogue_replacer,
                modified_content,
                flags=re.MULTILINE,
            )

            # --- 画像の相対パスを絶対URIに解決 ---
            # MarkdownやHTMLの画像パス指定を、入力ファイルの親ディレクトリを基準に絶対URIへ変換します。
            # ※ `input_path` から基準ディレクトリを算出して関数に渡します。
            base_dir = Path(input_path).parent
            modified_content = resolve_markdown_image_paths(modified_content, base_dir)

            # --- 改ページ処理 (見出し1と独自タグ) の適用 ---
            # 他のMarkdown固有の処理が終わった最後に呼び出し、最終的なHTML/CSSを付与する
            modified_content = preprocess_markdown_page_breaks(modified_content)

        # テキストファイルの場合
        elif file_suffix == ".txt":
            import html

            escaped = html.escape(content)
            # preタグで囲むことで改行とフォントを維持
            modified_content = (
                "<pre style='white-space: pre-wrap; font-family: monospace;'>"
                f"{escaped}</pre>"
            )
        else:
            modified_content = content

        # 前処理が不要な形式（docxなど）と、処理済みの内容を一時ファイルに書き出す
        if file_suffix in [".docx", ".rtf", ".odt"]:
            # バイナリファイルをコピー
            shutil.copy2(input_path, temp_modified_content_path)
        else:
            # テキストベースのファイルを書き出し
            with open(temp_modified_content_path, "w", encoding="utf-8") as f:
                f.write(modified_content)

    except Exception as e:
        # DOCXなどは 'utf-8' で読めないため、バイナリとして扱う
        if file_suffix in PANDOC_INPUT_FORMATS and file_suffix not in [".md", ".txt"]:
            try:
                shutil.copy2(input_path, temp_modified_content_path)
            except Exception as copy_e:
                raise Exception(
                    f"ドキュメントの前処理（コピー）に失敗しました: {copy_e}"
                )
        else:
            raise Exception(f"ドキュメントの前処理（読み込み）に失敗しました: {e}")

    # --- ステップ 2: Pandoc で HTML (一時ファイル) に変換 ---
    # マッピング辞書から入力フォーマットを取得
    input_format = PANDOC_INPUT_FORMATS.get(file_suffix, "gfm")  # 不明な場合はgfm扱い

    # .txtファイルの場合、自分で<pre>タグでHTML化しているので、入力形式を'html'として扱う
    if file_suffix == ".txt":
        input_format = "html"

    pandoc_cmd = [
        "pandoc",
        "--from",
        input_format,
        str(temp_modified_content_path),
        "-s",
        "--embed-resources",
        "--mathml",
        "--to",
        "html5",
        "-o",
        str(temp_html_path),
    ]
    logger.info(
        f"Pandoc (MD->HTML) 実行: {' '.join(pandoc_cmd)}", extra={"sensitive": True}
    )

    try:
        subprocess.run(
            pandoc_cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            check=True,
        )
    except FileNotFoundError:
        # finallyブロックで一時MDファイルが削除されるよう、エラーを再送出
        raise Exception(
            "Pandoc が見つかりません。\n"
            + "Markdown連携には Pandoc のインストールとPATH設定が必要です。"
        )
    except subprocess.CalledProcessError as e:
        error_details = f"STDOUT:\n{e.stdout}\n\nSTDERR:\n{e.stderr}"
        # finallyブロックで一時MDファイルが削除されるよう、エラーを再送出
        raise Exception(
            f"PandocでのHTML変換に失敗しました (ReturnCode {e.returncode}):\n"
            f"{error_details}"
        )

    # --- 生成されたHTMLにCSSを注入 ---
    reset_css = """
    <style>
        /* 1. 全称セレクタ(*)による一括リセットを廃止し、安全なリセットを行います */
        * {
            box-sizing: border-box;
        }

        /* 2. ページ全体とコンテナの設定 */
        html, body {
            margin: 0 !important;
            padding: 0 !important;
            width: 100% !important;
            height: 100% !important;
            background-color: white !important;
        }

        /* Pandocのデフォルトスタイル(max-width制限)を解除 */
        body, main, article, div, .markdown-body, .main-content {
            max-width: none !important;
            margin-left: 0 !important;
            margin-right: 0 !important;
            width: 100% !important;
        }

        /* 本文領域には適度な余白を与える */
        body {
            padding: 1.5rem !important;
        }

        /* 3. テキスト要素の挙動設定 */
        p, th, td, h1, h2, h3, h4, h5, h6 {
            max-width: none !important;
            word-break: break-all !important; /* 日本語の改行優先 */
            line-break: strict !important;
            text-align: justify !important;   /* 両端揃え */
        }

        /* 段落の余白調整 */
        p {
            margin-top: 0.5em !important;
            margin-bottom: 0.5em !important;
        }

        /* 4. リスト(ul, ol)の修正 - ここが重要 */
        ul, ol {
            /* マーカーを表示するための左余白を確保 */
            padding-left: 2em !important;
            margin-top: 0.5em !important;
            margin-bottom: 0.5em !important;
            margin-left: 0 !important;
            /* width: 100% を強制しない (インデント崩れの原因になるため) */
            width: auto !important;
            list-style-position: outside !important; /* マーカーをボックスの外に */
        }

        /* リスト項目 */
        li {
            display: list-item !important; /* 確実にリストアイテムとして扱う */
            text-align: left !important;   /* リストは左揃えの方が見やすい */
            padding-left: 0.2em !important;
        }

        /* リスト内のpタグの修正 */
        /* Pandocはリスト内を <p> で囲むことがあるため、余計な余白を消す */
        li > p {
            margin: 0 !important;
            display: block !important;
        }

        /* 入れ子のリスト */
        ul ul, ol ul, ul ol, ol ol {
            margin-top: 0 !important;
            margin-bottom: 0 !important;
        }

        /* 5. 画像 */
        img {
            max-width: 100% !important;
            height: auto !important;
        }

        /* 6. 中央揃えの復活 */
        *[align="center"], .center, .text-center {
            text-align: center !important;
            display: block !important;
            width: 100% !important;
        }
        *[align="center"] > *, .center > * {
            margin-left: auto !important;
            margin-right: auto !important;
        }

        /* 7. 台本形式(定義リスト)用CSS */
        .dialogue-row {
            display: grid;
            grid-template-columns: max-content 1fr;
            column-gap: 1.5em;
            margin-bottom: 1.0em;
            width: 100% !important;
            align-items: start;
        }
        .dialogue-row dt {
            grid-column: 1;
            font-weight: bold;
            white-space: nowrap;
            color: #333;
            margin: 0 !important;
        }
        .dialogue-row dd {
            grid-column: 2;
            margin: 0 !important;
            word-break: break-all !important;
            line-break: strict !important;
            text-align: justify !important;
            /* 通常のテキストルールを継承 */
        }

        /* 8. Synapsen独自インラインマーカークラス */
        mark.mark-sp-red, .mark-sp-red {
            display: inline !important;
            background: rgba(158, 61, 63, 0.5) !important;
        }
        mark.mark-sp-green, .mark-sp-green {
            display: inline !important;
            background: rgba(56, 180, 139, 0.5) !important;
        }
        mark.mark-sp-blue, .mark-sp-blue {
            display: inline !important;
            background: rgba(137, 195, 235, 0.5) !important;
        }
        mark.mark-sp-yellow, .mark-sp-yellow {
            display: inline !important;
            background: rgba(252, 200, 0, 0.5) !important;
        }
        mark.mark-sp-gray, .mark-sp-gray {
            display: inline !important;
            background: rgba(158, 139, 142, 0.5) !important;
        }
    </style>
    """

    try:
        with open(temp_html_path, "r", encoding="utf-8") as f:
            html_content = f.read()

        # </head> の直前に CSS を挿入
        if "</head>" in html_content:
            html_content = html_content.replace("</head>", f"{reset_css}\n</head>")
        else:
            # headがない場合は先頭に追加
            html_content = reset_css + html_content

        with open(temp_html_path, "w", encoding="utf-8") as f:
            f.write(html_content)

    except Exception as e:
        logger.warning(
            f"CSS注入に失敗しましたが続行します: {e}",
            extra={"sensitive": True},
        )

    # --- ステップ 3: Playwright で HTML を PDF に変換 ---
    playwright_paper_format = paper_size_str.upper()

    pw_instance = None
    browser = None
    page = None
    try:
        logger.info(
            f"Playwright (HTML->PDF) 実行: {temp_html_path.name}",
            extra={"sensitive": True},
        )
        pw_instance = sync_playwright().start()  # pyright: ignore[reportOptionalCall]
        browser = pw_instance.chromium.launch()
        page = browser.new_page()

        # HTMLファイルを開く
        page.goto(temp_html_path.as_uri(), wait_until="networkidle")

        # PDF保存
        page.pdf(
            path=str(output_pdf_path),
            format=playwright_paper_format,
            print_background=True,
            margin=pdf_margins,
        )
        logger.info(
            f"Playwright PDF変換完了: {output_pdf_path.name}", extra={"sensitive": True}
        )

    except PlaywrightError as e:
        # finallyブロックで一時MDファイルが削除されるよう、エラーを再送出
        raise Exception(
            "Playwright (Chromium) でのHTML->PDF変換に失敗しました。\n"
            + "Install_Poetry.bat を実行して Playwright が正しくインストールされているか確認してください。\n"
            + f"エラー: {e}"
        )
    except Exception as e:
        # finallyブロックで一時MDファイルが削除されるよう、エラーを再送出
        raise Exception(f"Playwright PDF変換中の予期せぬエラー: {e}")
    finally:
        # Playwrightセッションを必ず閉じる
        if page:
            page.close()
        if browser:
            browser.close()
        if pw_instance:
            pw_instance.stop()

        # 一時ファイルの削除
        if temp_html_path.is_file():
            try:
                temp_html_path.unlink()
            except Exception as e_del:
                logger.warning(
                    f"一時HTMLファイルの削除に失敗: {e_del}",
                    extra={"sensitive": True},
                )

        if temp_modified_content_path.is_file():
            try:
                temp_modified_content_path.unlink()
            except Exception as e_del:
                logger.warning(
                    f"一時処理ファイル({temp_modified_content_path.name})の削除に失敗: "
                    f"{e_del}",
                    extra={"sensitive": True},
                )


# ==============================================================================
# 付箋ノート出力 補助
# ==============================================================================


def get_sticky_note_css(bg_color: str) -> str:
    """
    付箋ノート用の共通CSSを生成して返す。
    Nexus、Web、Canvasなどの各コンポーネントから共通で呼び出される。
    """
    # 全てを1つのf-stringブロックにまとめることで、エスケープミスを防ぎます。
    # htmlとbodyの両方にマージン・パディング0を適用し、背景の隙間をなくします。
    # @page ディレクティブにより、PDFの「ページそのもの」の背景色を直接指定します。

    return f"""
<style>
@page {{
    background-color: {bg_color} !important;
}}
html, body {{
    width: 100% !important;
    height: 100% !important;
    margin: 0 !important;
    padding: 0 !important;
    background-color: {bg_color} !important;
    -webkit-print-color-adjust: exact !important;
    print-color-adjust: exact !important;
}}
.content-wrapper {{
    padding: 20px;
    background-color: {bg_color} !important;
}}
</style>
"""
