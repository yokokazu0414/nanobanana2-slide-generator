"""
NanaBanana2 スライド生成アプリ
章単位でプロンプトを貼り付け → 並列生成 → プレビュー → 保存/再生成
"""

from __future__ import annotations

import base64
import io
import json
import os
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import anthropic
import streamlit as st
from dotenv import load_dotenv
from google import genai
from google.genai import types
from PIL import Image, ImageDraw

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Emu, Pt
    from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
    _PPTX_AVAILABLE = True
except ImportError:
    _PPTX_AVAILABLE = False

# ── 設定 ────────────────────────────────────────────────────────────────────
load_dotenv(Path(__file__).resolve().parent / ".env")

SYSTEM_PROMPT_PATH = Path(__file__).resolve().parent.parent / "system_prompt_for_nanobanana.md"
MARKETING_DIR      = Path(__file__).resolve().parent.parent
TEMPLATE_PATH      = Path(__file__).resolve().parent.parent / "シン仕事術_テンプレート.pptx"

# ── Body Clip ──────────────────────────────────────────────────────────────────
try:
    from body_clipper import clip_body as _clip_body
    _CLIPPER_AVAILABLE = True
except ImportError:
    _CLIPPER_AVAILABLE = False

_CLIP_SELECTOR_PATH = Path(__file__).resolve().parent / "components" / "body_clip"
_CANVAS_AVAILABLE = _CLIP_SELECTOR_PATH.exists()

@st.cache_resource
def _get_clip_selector():
    return st.components.v1.declare_component(
        "body_clip_selector", path=str(_CLIP_SELECTOR_PATH)
    )


@st.cache_data
def _detect_body_zone(img_bytes: bytes) -> tuple[int, int, str]:
    """画像バイトからBody上端・下端（整数%）とメソッドを返す。キャッシュ済み。"""
    img = Image.open(io.BytesIO(img_bytes))
    result = _clip_body(img)
    return (
        max(30, min(70, int(result.top_pct * 100))),  # 最小30%でリードゾーンを確実に除外
        max(30, min(100, int(result.bottom_pct * 100))),
        result.method,
    )


@st.cache_data
def _load_logo_bytes() -> bytes:
    """テンプレートPPTXからロゴ画像バイトを抽出・キャッシュ。失敗時は空bytes。"""
    if not _PPTX_AVAILABLE or not TEMPLATE_PATH.exists():
        return b""
    try:
        tmpl = Presentation(str(TEMPLATE_PATH))
        for shape in tmpl.slides[0].shapes:
            if shape.shape_type == 13:   # MSO_SHAPE_TYPE.PICTURE
                return shape.image.blob
    except Exception:
        pass
    return b""


def _draw_body_overlay(
    img: Image.Image,
    top_pct: float, bot_pct: float,
    left_pct: float = 0.0, right_pct: float = 1.0,
) -> Image.Image:
    """スライドにBody領域を赤点線4辺で囲んだ画像を返す（塗りなし）"""
    overlay = img.copy().convert("RGBA")
    draw = ImageDraw.Draw(overlay, "RGBA")
    w, h = img.size
    x0, x1 = int(w * left_pct), int(w * right_pct)
    y0, y1 = int(h * top_pct), int(h * bot_pct)
    dash, gap, lw = 16, 8, 3
    color = (220, 30, 30, 255)
    for x in range(x0, x1, dash + gap):   # 上辺・下辺
        x2 = min(x + dash, x1)
        draw.line([(x, y0), (x2, y0)], fill=color, width=lw)
        draw.line([(x, y1), (x2, y1)], fill=color, width=lw)
    for y in range(y0, y1, dash + gap):   # 左辺・右辺
        y2 = min(y + dash, y1)
        draw.line([(x0, y), (x0, y2)], fill=color, width=lw)
        draw.line([(x1, y), (x1, y2)], fill=color, width=lw)
    return overlay.convert("RGB")


def _detect_project_dirs() -> list[Path]:
    """marketing/ 直下の シン仕事術NN フォルダを新しい順に返す"""
    import re as _re
    dirs = [
        d for d in MARKETING_DIR.iterdir()
        if d.is_dir() and _re.search(r'シン仕事術\d+', d.name)
    ]
    return sorted(dirs, key=lambda d: d.stat().st_mtime, reverse=True)


def _default_output_dir() -> str:
    dirs = _detect_project_dirs()
    if dirs:
        return str(dirs[0] / "Output")
    return str(MARKETING_DIR / "Output")


def _default_prompt_file() -> str:
    dirs = _detect_project_dirs()
    if dirs:
        candidates = list(dirs[0].glob("*NanaBanana2プロンプト集.md"))
        if candidates:
            return str(candidates[0])
    return ""


def _clip_control(label: str, sl_key: str, min_v: int, max_v: int) -> int:
    """スライダー＋矢印付き数値ボックスを横並びで表示。値（整数%）を返す。"""
    col_sl, col_num = st.columns([5, 2])
    with col_sl:
        st.slider(label, min_v, max_v, key=sl_key)
    # スライダーの現在値を数値ボックスに同期（スライダー操作時）
    st.session_state[f"n_{sl_key}"] = st.session_state[sl_key]
    with col_num:
        def _sync(_sk=sl_key):
            st.session_state[_sk] = int(st.session_state[f"n_{_sk}"])
        st.number_input(
            label, min_value=min_v, max_value=max_v, step=1,
            key=f"n_{sl_key}", on_change=_sync,
            label_visibility="collapsed",
        )
    return int(st.session_state[sl_key])


MODELS = [
    "gemini-3.1-flash-image-preview",   # デフォルト（通常スライド）
    "gemini-3-pro-image-preview",        # 詳細・複雑なスライド向け
    "gemini-2.5-flash-image",
    "imagen-4.0-generate-001",
    "imagen-4.0-fast-generate-001",
]
COLS = 3  # グリッド列数

# ── レビュープロンプト ────────────────────────────────────────────────────────
OCR_PROMPT = """このスライド画像を見て、3つのゾーンのテキストを抽出してください。
JSON形式のみで返答してください（他のテキスト不要）。

{
  "title": "スライド最上部の大きな見出し。**必ず1行（20文字以内）**。長ければ核心のみ残して短縮",
  "lead": "タイトル下の水平線の直後にある短いサブタイトル（1行のみ・30文字以内）。水平線より上の文字はtitleに含む",
  "bottom": "スライド最下部の結論文（1〜2行）。30文字を超える場合は意味の切れ目で\\nを1か所挿入して2行に分割"
}

## テンプレートのゾーン位置（スライド全体高さ = 100%）
- **title**:  上端 3% ～ 10%（スライド上部）
- 水平区切り線: 10%付近（title直下）
- **lead**:   10% ～ 25%（区切り線直下）
- **body**:   25% ～ 86%（本文・図表エリア）
- **bottom**: 86% ～ 94%（スライド下部）

## 各ゾーンの見分け方
- **title**: 最上部にある最大フォントの太字テキスト（水平線より上か同じ高さ）
- **lead**: 水平区切り線の直下にある細字・グレーの短い1行サブタイトル。本文より上
- **bottom**: スライド下端近くにある太字の結論文。図・本文より下

## 厳守事項
- titleは必ず1行・20文字以内。長い場合は情報を圧縮して短縮（省略記号は使わない）
- leadはtitleと異なる別の文。titleの言い換えや補足の場合は1行だけ残す
- 存在しないゾーンは "" を返す"""

REVIEW_PROMPT = """あなたはマッキンゼーのシニアコンサルタントです。
経営者向けプレゼンテーションを長年レビューしてきた視点で、このスライドを厳しく評価してください。
必ず JSON 形式のみで返答してください。

## 評価基準

### ルール違反（即NG）
1. **Green禁止** - 緑色・グリーン系がスライドに使われていないか
2. **メタデータ表示** - "Slide #"、"Title (Topic):"、"Lead message"、"Bottom message" 等のラベルが出ていないか
3. **NGラベル** - "アクション"、"インプット"、"アウトプット" 等の指示ラベルが出ていないか
4. **打ち消し線** - strikethroughテキストが使われていないか（読みにくく非プロフェッショナル）
5. **矢印スタイル** - シェブロン（▷ 型）矢印ではなく細い実線矢印（→）か
6. **リード文の飾り** - リード文の左・上に装飾アイコンや四角い飾りがないか

### 品質評価（コンサル視点）
7. **Lead文あり** - タイトル直下にリード文（1行・グレー細字）が表示されているか
8. **ボトムメッセージ** - 最下部に結論1文が Deep Navy 太字で表示されているか（白文字はNG）
9. **余白・詰め込み** - 情報が詰め込まれすぎず、余白が十分あるか
10. **1スライド1メッセージ** - 主張が1つに絞られているか。情報過多でないか
11. **インフォグラフィック** - ビジュアルが意味を伝えているか（テキストのみは低評価）
12. **プロフェッショナル感** - 経営者に見せられる品質か。アマチュアな見た目になっていないか

## 出力形式（JSON のみ・他のテキスト禁止）

{
  "ok": true または false,
  "score": 1〜10の整数（10が最高品質・7未満はNG扱い）,
  "issues": ["具体的な問題点1（日本語・コンサル視点）", "問題点2"],
  "suggestion": "最も重要な改善点を1文で（日本語・辛口でOK）"
}

スコア7以上かつissues0件のみ ok: true。それ以外は ok: false。"""


# ── ユーティリティ ────────────────────────────────────────────────────────────
@st.cache_data
def load_system_prompt() -> str:
    if SYSTEM_PROMPT_PATH.exists():
        return SYSTEM_PROMPT_PATH.read_text(encoding="utf-8")
    return ""


def parse_prompts(text: str) -> list[dict]:
    """--- 区切りのテキストを個別スライドに分解する"""
    slides = []
    blocks = re.split(r"\n---\n|\n---$|^---\n", text.strip())
    for block in blocks:
        block = block.strip()
        if not block:
            continue
        num_m = re.search(r"\*\*Slide #:\*\*\s*(\d+)", block)
        if not num_m:
            continue
        num = int(num_m.group(1))
        title_m = re.search(r"\*\*Title \(Topic\):\*\*\s*(.+)", block)
        title = title_m.group(1).strip() if title_m else f"スライド{num:02d}"
        # ファイル名用に安全化（日本語・英数字・ハイフン以外を_に）
        safe = re.sub(r"[^\w\u3040-\u309F\u30A0-\u30FF\u4E00-\u9FFF\-]", "_", title)[:25]
        slides.append(dict(
            num=num,
            title=title,
            safe_title=safe,
            prompt=block,
            image=None,
            error="",
            review=None,   # None=未レビュー / dict=レビュー結果
        ))
    slides.sort(key=lambda s: s["num"])
    return slides


def parse_prompts_with_chapters(text):
    first_slide = text.find("**Slide #:**")
    deck_overview = text[:first_slide].strip() if first_slide > 0 else ""
    import re as _re
    ch_matches = list(_re.compile(r"^## .+$", _re.MULTILINE).finditer(text))
    slides, chapters = [], []
    for i, m in enumerate(ch_matches):
        name = m.group(0)[3:].strip()
        start = m.end()
        end = ch_matches[i + 1].start() if i + 1 < len(ch_matches) else len(text)
        chunk = parse_prompts(text[start:end])
        if not chunk:
            continue
        for s in chunk:
            s["chapter_name"] = name
        chapters.append({"name": name, "slide_nums": [s["num"] for s in chunk]})
        slides.extend(chunk)
    slides.sort(key=lambda s: s["num"])
    return deck_overview, chapters, slides


JAPANESE_INSTRUCTION = "\n\n【重要】すべてのテキストを日本語で出力すること。英語は使わない。"
IMAGE_FORCE_INSTRUCTION = "\n\n【最重要】必ずスライド画像を1枚生成すること。テキストのみで返答することは禁止。"

# APIに送信する前にメタデータ行を除去する
_META_PATTERN = re.compile(r'^\*\*(Slide #|Title \(Topic\)):\*\*.*$', re.MULTILINE)

def _clean_prompt(prompt: str) -> str:
    """Slide # / Title (Topic) 等の管理用メタデータ行をAPIに送らない"""
    return _META_PATTERN.sub('', prompt).strip()


def _try_generate(client, model_name: str, contents: str, system_instruction: str):
    """1回のAPI呼び出しを行い (image, error) を返す"""
    resp = client.models.generate_content(
        model=model_name,
        contents=contents,
        config=types.GenerateContentConfig(
            system_instruction=system_instruction,
            response_modalities=["TEXT", "IMAGE"],
        ),
    )
    if not resp.candidates:
        return None, "レスポンスが空でした（安全フィルターによりブロックされた可能性があります）"
    candidate = resp.candidates[0]
    if not candidate.content or not candidate.content.parts:
        reason = getattr(candidate, "finish_reason", "不明")
        return None, f"画像パーツが空でした（finish_reason: {reason}）"
    for part in candidate.content.parts:
        if getattr(part, "inline_data", None):
            img = Image.open(io.BytesIO(part.inline_data.data))
            return img, ""
    return None, "text_only"  # リトライ用の内部コード


def call_gemini(
    prompt: str,
    system_prompt: str,
    model_name: str,
    api_key: str,
    max_retries: int = 2,
) -> tuple[Image.Image | None, str]:
    """Gemini API を呼び出して画像を返す。テキストのみの場合は自動リトライ。"""
    client = genai.Client(api_key=api_key)
    cleaned = _clean_prompt(prompt)
    contents = cleaned + JAPANESE_INSTRUCTION + IMAGE_FORCE_INSTRUCTION
    system_instruction = system_prompt + JAPANESE_INSTRUCTION + IMAGE_FORCE_INSTRUCTION

    for attempt in range(max_retries):
        try:
            img, err = _try_generate(client, model_name, contents, system_instruction)
            if img is not None:
                return img, ""
            if err != "text_only":
                return None, err
            # テキストのみ → リトライ（最終試行は通常のエラーとして返す）
            if attempt == max_retries - 1:
                return None, "画像が生成されませんでした（テキストのみ返答が続きました）"
        except Exception as e:
            if attempt == max_retries - 1:
                return None, str(e)
    return None, "不明なエラー"


def review_slide_image(img: Image.Image, anthropic_key: str) -> dict:
    """Claude Vision でスライド画像をレビューし、{ok, score, issues, suggestion} を返す"""
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    img_b64 = base64.b64encode(buf.getvalue()).decode()

    client = anthropic.Anthropic(api_key=anthropic_key)
    resp = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=512,
        messages=[{
            "role": "user",
            "content": [
                {
                    "type": "image",
                    "source": {"type": "base64", "media_type": "image/png", "data": img_b64},
                },
                {"type": "text", "text": REVIEW_PROMPT},
            ],
        }]
    )
    text = resp.content[0].text.strip()
    match = re.search(r'\{.*\}', text, re.DOTALL)
    if match:
        try:
            return json.loads(match.group())
        except json.JSONDecodeError:
            pass
    return {"ok": False, "score": 0, "issues": ["レビュー結果のパースに失敗しました"], "suggestion": ""}


def ocr_slide_zones(img: Image.Image, anthropic_key: str) -> dict:
    """Claude Vision でスライドのタイトル・リード・ボトムメッセージを読み取る"""
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    img_b64 = base64.b64encode(buf.getvalue()).decode()

    client = anthropic.Anthropic(api_key=anthropic_key)
    resp = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=512,
        messages=[{
            "role": "user",
            "content": [
                {"type": "image", "source": {"type": "base64", "media_type": "image/png", "data": img_b64}},
                {"type": "text", "text": OCR_PROMPT},
            ],
        }]
    )
    text = resp.content[0].text.strip()
    match = re.search(r'\{.*\}', text, re.DOTALL)
    if match:
        try:
            return json.loads(match.group())
        except json.JSONDecodeError:
            pass
    return {"title": "", "lead": "", "bottom": ""}


def generate_batch(
    slides: list[dict],
    system_prompt: str,
    model_name: str,
    api_key: str,
    max_workers: int,
) -> dict[int, tuple[Image.Image | None, str]]:
    """複数スライドを並列生成。{slide_num: (image, error)} を返す"""
    results: dict[int, tuple] = {}
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        futures = {
            ex.submit(call_gemini, s["prompt"], system_prompt, model_name, api_key): s["num"]
            for s in slides
        }
        for future in as_completed(futures):
            num = futures[future]
            results[num] = future.result()
    return results


def _backup_if_exists(path: Path) -> None:
    """既存ファイルを OldFiles/ へ移動する"""
    if path.exists():
        old_dir = path.parent / "OldFiles"
        old_dir.mkdir(parents=True, exist_ok=True)
        path.rename(old_dir / path.name)


def save_image(img: Image.Image, slide: dict, folder: str) -> Path:
    out_dir = Path(folder)
    out_dir.mkdir(parents=True, exist_ok=True)
    filename = f"slide_{slide['num']:02d}_{slide['safe_title']}.png"
    path = out_dir / filename
    _backup_if_exists(path)
    img.save(path, "PNG")
    return path


# ── PPTX 生成 ────────────────────────────────────────────────────────────────
_DEEP_NAVY  = (0x00, 0x4B, 0x87)
_MED_GRAY   = (0x7F, 0x7F, 0x7F)
_DARK_TEXT  = (0x0D, 0x0D, 0x0D)

# テンプレート実測値（EMU整数）— シン仕事術_テンプレート.pptx より
_TW = 9144000   # スライド幅
_TH = 6858000   # スライド高さ
_LOGO_L, _LOGO_T, _LOGO_W, _LOGO_H = 7308304, 116632,  1583883, 469126
_SEP_L,  _SEP_T,  _SEP_W           = 249837,  692696,  8642350
_TTL_L,  _TTL_T,  _TTL_W, _TTL_H  = 265041,  231031,  6467547, 461665
_LED_L,  _LED_T,  _LED_W, _LED_H  = 275904,  692696,  8640667, 1024896
_BOT_L,  _BOT_T,  _BOT_W, _BOT_H  = 275903,  5907842, 8640667, 544765
_FTR_L,  _FTR_T,  _FTR_W, _FTR_H  = 2531453, 6488871, 4107599, 365125
_PGN_L,  _PGN_T,  _PGN_W, _PGN_H  = 6457950, 6356351, 2057400, 365125
_BZONE_TOP = _LED_T + _LED_H   # 1717592 — ボディ領域の上端（リード下端）
_BZONE_BOT = _BOT_T            # 5907842 — ボディ領域の下端（ボトム上端）

# Body Clip スライダーの初期値（画像高さ比）
_BODY_TOP    = _BZONE_TOP / _TH   # ≈ 0.250
_BODY_BOTTOM = _BZONE_BOT / _TH   # ≈ 0.861


def _extract_section_from_prompt(prompt: str, section: str) -> str:
    """プロンプトブロックから指定セクションの最初の段落を取得する"""
    pattern = rf"#\s+{section}[^#\n]*\n(.*?)(?=\n#|\Z)"
    m = re.search(pattern, prompt, re.DOTALL)
    if not m:
        return ""
    lines = []
    for line in m.group(1).splitlines():
        stripped = line.strip()
        if not stripped:
            break
        lines.append(stripped)
    return "\n".join(lines)


def _add_tb(slide, left, top, width, height, text, size, bold, rgb,
            font_name="メイリオ", align=None, auto_size=None):
    """テキストボックスを追加（座標はEMU整数）"""
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
    txBox = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(width), Emu(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    if auto_size is not None:
        tf.auto_size = auto_size
    para = tf.paragraphs[0]
    para.alignment = align if align is not None else PP_ALIGN.LEFT
    run = para.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = font_name
    run.font.color.rgb = RGBColor(*rgb)


def _add_bottom_tb(slide, text: str) -> None:
    """ボトムメッセージを追加。\\n で2行対応し、行数に応じて上端を調整。"""
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE

    lines = text.split("\n") if text else [""]
    is_two = len(lines) >= 2

    # 2行の場合は1行分だけ上に移動（ボックスの底端を揃える）
    _LINE_H = 365000    # 24pt × 1.2 line spacing ≈ 365000 EMU
    top  = _BOT_T - (_LINE_H if is_two else 0)
    h    = _BOT_H + (_LINE_H if is_two else 0)

    txBox = slide.shapes.add_textbox(Emu(_BOT_L), Emu(top), Emu(_BOT_W), Emu(h))
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, line in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = line
        run.font.size = Pt(24)
        run.font.bold = False
        run.font.name = "メイリオ"
        run.font.color.rgb = RGBColor(*_DEEP_NAVY)


def _add_sep_xml(slide) -> None:
    """テンプレートと同構造のコネクタ線をグレーRGBで追加。テーマカラー継承を完全に回避。"""
    from lxml import etree
    xml = (
        '<p:cxnSp'
        ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<p:nvCxnSpPr>'
        '<p:cNvPr id="10001" name="sep_line"/>'
        '<p:cNvCxnSpPr/>'
        '<p:nvPr/>'
        '</p:nvCxnSpPr>'
        '<p:spPr>'
        '<a:xfrm><a:off x="{l}" y="{t}"/><a:ext cx="{w}" cy="0"/></a:xfrm>'
        '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
        '<a:ln w="9525" cap="flat" cmpd="sng">'
        '<a:solidFill><a:srgbClr val="7F7F7F"/></a:solidFill>'
        '</a:ln>'
        '</p:spPr>'
        '</p:cxnSp>'
    ).format(l=_SEP_L, t=_SEP_T, w=_SEP_W)
    slide.shapes._spTree.append(etree.fromstring(xml.encode("utf-8")))


def _add_slidenum_xml(slide, num: int) -> None:
    """スライド番号をPPTXフィールドコード（slidenum）で追加。PowerPointで動的更新される。"""
    import uuid
    from lxml import etree
    fld_id = "{" + str(uuid.uuid4()).upper() + "}"
    # ページ番号はスライド中央下（フッターと同じY位置、中央揃え）
    cx = 2057400
    lx = (_TW - cx) // 2   # スライド中央
    xml = (
        '<p:sp'
        ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<p:nvSpPr>'
        '<p:cNvPr id="10002" name="pg_num"/>'
        '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        '<p:nvPr/>'
        '</p:nvSpPr>'
        '<p:spPr>'
        '<a:xfrm><a:off x="{lx}" y="{t}"/><a:ext cx="{cx}" cy="{h}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:noFill/>'
        '<a:ln><a:noFill/></a:ln>'
        '</p:spPr>'
        '<p:txBody>'
        '<a:bodyPr/><a:lstStyle/>'
        '<a:p>'
        '<a:pPr algn="ctr"/>'
        '<a:fld id="{fld_id}" type="slidenum">'
        '<a:rPr lang="ja-JP" sz="900" dirty="0">'
        '<a:solidFill><a:srgbClr val="7F7F7F"/></a:solidFill>'
        '<a:latin typeface="メイリオ"/>'
        '</a:rPr>'
        '<a:t>{num}</a:t>'
        '</a:fld>'
        '</a:p>'
        '</p:txBody>'
        '</p:sp>'
    ).format(lx=lx, t=_FTR_T, cx=cx, h=_PGN_H, fld_id=fld_id, num=num)
    slide.shapes._spTree.append(etree.fromstring(xml.encode("utf-8")))


def build_pptx_bytes(slides: list[dict]) -> bytes:
    """テンプレート実測値に基づきPPTXを生成してbytesで返す。"""
    from pptx.dml.color import RGBColor

    prs = Presentation()
    prs.slide_width  = Emu(_TW)
    prs.slide_height = Emu(_TH)
    blank = prs.slide_layouts[6]

    logo_bytes = _load_logo_bytes()
    bzone_top_frac = _BZONE_TOP / _TH
    bzone_bot_frac = _BZONE_BOT / _TH
    max_w_emu = _BOT_W
    max_h_emu = _BZONE_BOT - _BZONE_TOP

    for s in slides:
        if not s.get("image"):
            continue

        num = s["num"]

        # テキスト（OCR結果優先、なければプロンプト抽出）
        if f"ppt_title_{num}" in st.session_state:
            title  = st.session_state[f"ppt_title_{num}"]
            lead   = st.session_state[f"ppt_lead_{num}"]
            bottom = st.session_state[f"ppt_bottom_{num}"]
        else:
            prompt = st.session_state.edit_prompts.get(num, s["prompt"])
            title  = _extract_section_from_prompt(prompt, "スライドタイトル") or s["title"]
            lead   = _extract_section_from_prompt(prompt, "リード")
            bottom = _extract_section_from_prompt(prompt, r"ボトムメッセージ[^#\n]*")

        # Body clip値
        top_pct   = st.session_state.get(f"stop_{num}",  int(_BODY_TOP * 100)) / 100
        bot_pct   = st.session_state.get(f"sbot_{num}",  int(_BODY_BOTTOM * 100)) / 100
        left_pct  = st.session_state.get(f"sleft_{num}", 0) / 100
        right_pct = st.session_state.get(f"sright_{num}", 100) / 100

        img: Image.Image = s["image"].convert("RGB")
        w, h = img.size
        body_img = img.crop((
            int(w * left_pct), int(h * top_pct),
            int(w * right_pct), int(h * bot_pct),
        ))

        # クリップ範囲がボディゾーン外にかかる場合は追加トリム
        clip_span = max(bot_pct - top_pct, 0.01)
        y0t = int(body_img.height * max(bzone_top_frac - top_pct, 0) / clip_span)
        y1t = body_img.height - int(body_img.height * max(bot_pct - bzone_bot_frac, 0) / clip_span)
        if y0t > 0 or y1t < body_img.height:
            body_img = body_img.crop((0, y0t, body_img.width, max(y1t, y0t + 1)))

        slide = prs.slides.add_slide(blank)

        # ── ロゴ（右上）
        if logo_bytes:
            slide.shapes.add_picture(
                io.BytesIO(logo_bytes),
                Emu(_LOGO_L), Emu(_LOGO_T), Emu(_LOGO_W), Emu(_LOGO_H),
            )

        # ── 区切り線（グレーコネクタ、テーマカラー非継承）
        _add_sep_xml(slide)

        # ── タイトル（24pt Bold、1行のみ使用）
        title_1line = title.split("\n")[0]   # 複数行のときは先頭行のみ
        _add_tb(slide, _TTL_L, _TTL_T, _TTL_W, _TTL_H, title_1line,
                24, True, _DARK_TEXT,
                auto_size=MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT)

        # ── リード（24pt Regular、#0D0D0D、形状自動フィット）
        if lead:
            _add_tb(slide, _LED_L, _LED_T, _LED_W, _LED_H, lead,
                    24, False, _DARK_TEXT,
                    auto_size=MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT)

        # ── ボディ画像（リード下端〜ボトム上端のゾーンに収める）
        bw, bh = body_img.size
        h_from_w = int(max_w_emu * bh / bw) if bw else max_h_emu
        pic_kw = {"width": Emu(max_w_emu)} if h_from_w <= max_h_emu else {"height": Emu(max_h_emu)}
        buf = io.BytesIO()
        body_img.save(buf, format="PNG")
        buf.seek(0)
        slide.shapes.add_picture(buf, Emu(_BOT_L), Emu(_BZONE_TOP), **pic_kw)

        # ── ボトムメッセージ（24pt 中央揃え Deep Navy、1〜2行対応）
        if bottom:
            _add_bottom_tb(slide, bottom)

        # ── フッター（中央揃え）
        _add_tb(slide, _FTR_L, _FTR_T, _FTR_W, _FTR_H,
                "Copyright Leading Change . All Right Reserved.",
                9, False, _MED_GRAY, align=PP_ALIGN.CENTER)

        # ── ページ番号（PPTXフィールドコード・スライド中央）
        _add_slidenum_xml(slide, num)

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()


# ── セッション状態初期化 ──────────────────────────────────────────────────────
def _init_state():
    defaults = {
        "slides": [],
        "edit_prompts": {},
        "all_parsed": [],
        "chapters": [],
        "deck_overview": "",
        "loaded_project": "",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


# ── メイン ────────────────────────────────────────────────────────────────────
def main():
    st.set_page_config(page_title="🍌 NanaBanana2 ジェネレーター", layout="wide")
    _init_state()

    # ── サイドバー ──────────────────────────────────────────────────────────
    with st.sidebar:
        st.header("⚙️ 設定")
        api_key = st.text_input(
            "Gemini API キー",
            type="password",
            value=os.getenv("GEMINI_API_KEY", ""),
        )
        model_name = st.selectbox("モデル", MODELS)

        # プロジェクトフォルダ選択
        project_dirs = _detect_project_dirs()
        project_names = [d.name for d in project_dirs]
        selected_project = st.selectbox(
            "プロジェクト",
            options=project_names,
            index=0 if project_names else None,
            help="marketing/ 内のシン仕事術フォルダ（新しい順）",
        )
        selected_project_path = MARKETING_DIR / selected_project if selected_project else None
        output_dir = st.text_input(
            "保存先フォルダ",
            value=str(selected_project_path / "Output") if selected_project_path else _default_output_dir(),
        )

        # プロジェクト切替時に自動でプロンプト集を解析
        project_key = str(selected_project_path) if selected_project_path else ""
        if project_key and project_key != st.session_state.loaded_project:
            candidates = list(selected_project_path.glob("*NanaBanana2プロンプト集.md"))
            if candidates:
                content = candidates[0].read_text(encoding="utf-8")
                deck_ov, chs, all_slides = parse_prompts_with_chapters(content)
                st.session_state.deck_overview = deck_ov
                st.session_state.chapters = chs
                st.session_state.all_parsed = all_slides
                st.session_state.loaded_project = project_key
                for s in all_slides:
                    st.session_state[f"slide_chk_{s['num']}"] = False
                st.rerun()

        max_workers = st.slider(
            "並列生成数",
            min_value=1, max_value=6, value=3,
            help="同時生成数。多いと速いがレート制限に注意",
        )
        anthropic_key = st.text_input(
            "Anthropic API キー（レビュー用）",
            type="password",
            value=os.getenv("ANTHROPIC_API_KEY", ""),
            help="スライドレビューに Claude Vision を使用します",
        )

        st.divider()
        st.caption(f"システムプロンプト: {SYSTEM_PROMPT_PATH.name}")
        if SYSTEM_PROMPT_PATH.exists():
            st.success("✅ 読み込み済み")
        else:
            st.error("❌ ファイルが見つかりません")

        st.divider()
        # 一括レビュー & NG自動再生成
        done_slides = [s for s in st.session_state.slides if s["image"]]
        can_review = bool(done_slides and anthropic_key and api_key)
        if st.button(
            f"🔍 一括レビュー（{len(done_slides)}枚）",
            disabled=not can_review,
            use_container_width=True,
            help="Claude Vision で全スライドをレビューします",
        ):
            prog = st.progress(0, text="レビュー中...")
            for i, s in enumerate(done_slides):
                try:
                    s["review"] = review_slide_image(s["image"], anthropic_key)
                except Exception as e:
                    s["review"] = {"ok": False, "score": 0, "issues": [str(e)], "suggestion": ""}
                prog.progress((i + 1) / len(done_slides), text=f"レビュー中 {i+1}/{len(done_slides)}...")
            prog.empty()
            st.rerun()

        ng_slides = [s for s in st.session_state.slides if s["image"] and s.get("review") and not s["review"]["ok"]]
        if st.button(
            f"⚡ NG再生成（{len(ng_slides)}枚）",
            disabled=not (ng_slides and api_key),
            use_container_width=True,
            type="primary" if ng_slides else "secondary",
            help="レビューでNGとなったスライドを自動再生成します",
        ):
            system_prompt = load_system_prompt()
            with st.spinner(f"⚡ {len(ng_slides)} 枚を再生成中..."):
                results = generate_batch(ng_slides, system_prompt, model_name, api_key, max_workers)
            for s in st.session_state.slides:
                if s["num"] in results:
                    img, err = results[s["num"]]
                    s["image"] = img
                    s["error"] = err
                    s["review"] = None  # 再生成後はレビューリセット
            st.rerun()

        st.divider()
        # 全保存ボタン
        if st.button(f"💾 全て保存（{len(done_slides)}枚）", disabled=not done_slides):
            saved = []
            for s in done_slides:
                p = save_image(s["image"], s, output_dir)
                saved.append(p.name)
            st.success(f"{len(saved)} 枚を保存しました\n📁 {output_dir}")

        # Body 一括保存
        if _CLIPPER_AVAILABLE and done_slides:
            if st.button(f"✂️ Body 一括保存（{len(done_slides)}枚）", use_container_width=True):
                saved = []
                for s in done_slides:
                    n = s["num"]
                    t  = st.session_state.get(f"stop_{n}")
                    b  = st.session_state.get(f"sbot_{n}")
                    lf = st.session_state.get(f"sleft_{n}", 0)
                    rt = st.session_state.get(f"sright_{n}", 100)
                    if t is None:
                        buf = io.BytesIO()
                        s["image"].save(buf, format="PNG")
                        t, b, _ = _detect_body_zone(buf.getvalue())
                    pimg = s["image"].convert("RGB")
                    pw, ph = pimg.size
                    body = pimg.crop((
                        int(pw * lf / 100), int(ph * t / 100),
                        int(pw * rt / 100), int(ph * b / 100),
                    ))
                    fname = f"body_{n:02d}_{s['safe_title']}.png"
                    out_path = Path(output_dir) / fname
                    _backup_if_exists(out_path)
                    Path(output_dir).mkdir(parents=True, exist_ok=True)
                    body.save(str(out_path))
                    saved.append(fname)
                st.success(f"✅ {len(saved)} 枚を保存")

        if st.session_state.slides:
            st.divider()
            if st.button("🗑️ リセット（全クリア）"):
                st.session_state.slides = []
                st.session_state.edit_prompts = {}
                st.rerun()
    # ── スライド選択 UI ──────────────────────────────────────────────────────
    all_parsed = st.session_state.all_parsed
    if not all_parsed:
        st.info("サイドバーでプロジェクトを選択すると、スライド一覧が表示されます。")
    else:
        st.subheader(f"📋 スライド選択（全{len(all_parsed)}枚）")
        col_all, col_none = st.columns(2)
        with col_all:
            if st.button("✅ 全て選択", use_container_width=True):
                for s in all_parsed:
                    st.session_state[f"slide_chk_{s['num']}"] = True
                st.rerun()
        with col_none:
            if st.button("❌ 全て解除", use_container_width=True):
                for s in all_parsed:
                    st.session_state[f"slide_chk_{s['num']}"] = False
                st.rerun()

        for chapter in st.session_state.chapters:
            ch_nums = chapter["slide_nums"]
            ch_slides = [s for s in all_parsed if s["num"] in ch_nums]
            with st.expander(f"📖 {chapter['name']}", expanded=False):
                col_ca, col_cn = st.columns(2)
                with col_ca:
                    if st.button("✅ 章を全選択", key=f"ch_a_{chapter['name']}", use_container_width=True):
                        for n in ch_nums:
                            st.session_state[f"slide_chk_{n}"] = True
                        st.rerun()
                with col_cn:
                    if st.button("❌ 章を解除", key=f"ch_n_{chapter['name']}", use_container_width=True):
                        for n in ch_nums:
                            st.session_state[f"slide_chk_{n}"] = False
                        st.rerun()
                cols4 = st.columns(4)
                for i, slide in enumerate(ch_slides):
                    with cols4[i % 4]:
                        st.checkbox(
                            f"#{slide['num']:02d} {slide['title'][:16]}",
                            key=f"slide_chk_{slide['num']}",
                        )

        st.divider()
        selected_slides = [s for s in all_parsed if st.session_state.get(f"slide_chk_{s['num']}", False)]
        done_nums = {s["num"] for s in st.session_state.slides if s.get("image")}
        new_only = [s for s in selected_slides if s["num"] not in done_nums]

        col_m, col_b = st.columns([2, 3])
        with col_m:
            st.metric("選択中", f"{len(selected_slides)} 枚", delta=f"未生成 {len(new_only)} 枚" if new_only else None)
        with col_b:
            disabled = not selected_slides or not api_key or not SYSTEM_PROMPT_PATH.exists()
            btn_label = f"🚀 {len(new_only)} 枚を生成" if new_only else "🔄 選択済みを再生成"
            if st.button(btn_label, type="primary", disabled=disabled, use_container_width=True):
                system_prompt = load_system_prompt()
                if st.session_state.deck_overview:
                    system_prompt = system_prompt + "\n\n" + st.session_state.deck_overview
                existing_nums = {s["num"] for s in st.session_state.slides}
                for s in selected_slides:
                    if s["num"] not in existing_nums:
                        st.session_state.slides.append({**s, "image": None, "error": "", "review": None})
                st.session_state.slides.sort(key=lambda x: x["num"])
                to_gen = [s for s in st.session_state.slides if s["num"] in {ns["num"] for ns in new_only}]
                with st.spinner(f"🍌 {len(to_gen)} 枚を並列生成中..."):
                    results = generate_batch(to_gen, system_prompt, model_name, api_key, max_workers)
                for s in st.session_state.slides:
                    if s["num"] in results:
                        img, err = results[s["num"]]
                        s["image"] = img
                        s["error"] = err
                st.rerun()


    # ── プレビューグリッド ──────────────────────────────────────────────────
    slides = st.session_state.slides
    if not slides:
        st.info("上のエリアにプロンプトを貼り付けて「生成開始」を押してください。")
        return

    done_count  = sum(1 for s in slides if s["image"])
    error_count = sum(1 for s in slides if s["error"])
    st.subheader(f"🖼️ {done_count}/{len(slides)} 枚生成済み" + (f"　⚠️ {error_count} 件エラー" if error_count else ""))

    # 3列グリッド
    for row_start in range(0, len(slides), COLS):
        row_slides = slides[row_start : row_start + COLS]
        cols = st.columns(COLS)

        for col_idx, slide in enumerate(row_slides):
            with cols[col_idx]:
                num = slide["num"]
                st.markdown(f"**#{num:02d}** {slide['title']}")

                # ── 画像あり ──────────────────────────────────────
                if slide["image"]:
                    st.image(slide["image"], use_container_width=True)

                    # レビュー結果バッジ
                    review = slide.get("review")
                    if review is not None:
                        if review["ok"]:
                            st.success(f"✅ OK（スコア {review['score']}/10）")
                        else:
                            st.error(f"❌ NG（スコア {review['score']}/10）")
                            for issue in review.get("issues", []):
                                st.caption(f"・{issue}")
                            if review.get("suggestion"):
                                st.caption(f"💡 {review['suggestion']}")

                    b_save, b_regen = st.columns(2)
                    with b_save:
                        if st.button("💾 保存", key=f"save_{num}", use_container_width=True):
                            path = save_image(slide["image"], slide, output_dir)
                            st.success(f"✅ {path.name}")
                    with b_regen:
                        if st.button("🔄 再生成", key=f"regen_{num}", use_container_width=True):
                            current_prompt = st.session_state.edit_prompts.get(num, slide["prompt"])
                            with st.spinner(f"#{num} 再生成中..."):
                                img, err = call_gemini(current_prompt, load_system_prompt(), model_name, api_key)
                            slide["image"] = img
                            slide["error"] = err
                            slide["review"] = None
                            st.rerun()

                    # Body Clip
                    if _CLIPPER_AVAILABLE:
                        with st.expander("✂️ Body Clip"):
                            key_top = f"stop_{num}"
                            key_bot = f"sbot_{num}"
                            if key_top not in st.session_state:
                                buf = io.BytesIO()
                                slide["image"].save(buf, format="PNG")
                                t, b, method = _detect_body_zone(buf.getvalue())
                                st.session_state[key_top] = t
                                st.session_state[key_bot] = b
                            else:
                                method = ""
                            for k, dv in [(f"sleft_{num}", 0), (f"sright_{num}", 100)]:
                                if k not in st.session_state:
                                    st.session_state[k] = dv

                            # ── ドラッグ選択（カスタムコンポーネント）──
                            if _CANVAS_AVAILABLE:
                                orig_img = slide["image"].convert("RGB")
                                # 通信量削減のため表示用に縮小
                                dw = 600
                                dh = int(dw * orig_img.height / orig_img.width)
                                disp_img = orig_img.resize((dw, dh))
                                buf = io.BytesIO()
                                disp_img.save(buf, format="JPEG", quality=80)
                                img_b64 = base64.b64encode(buf.getvalue()).decode()

                                result = _get_clip_selector()(
                                    img_b64=img_b64,
                                    top_pct=st.session_state.get(key_top, int(_BODY_TOP * 100)) / 100,
                                    bot_pct=st.session_state.get(key_bot, int(_BODY_BOTTOM * 100)) / 100,
                                    key=f"clipsel_{num}",
                                    default=None,
                                )
                                # setComponentValue が自動でリランを起こすので st.rerun() 不要
                                if result and isinstance(result, dict):
                                    st.session_state[key_top] = max(0,  min(70,  result.get("top",    25)))
                                    st.session_state[key_bot] = max(30, min(100, result.get("bottom", 86)))

                            # ── スライダー（微調整用）──────────────────
                            top_v   = _clip_control("上端 (%)",  key_top,          0,   70)
                            bot_v   = _clip_control("下端 (%)",  key_bot,          30, 100)
                            left_v  = _clip_control("左端 (%)",  f"sleft_{num}",   0,   49)
                            right_v = _clip_control("右端 (%)",  f"sright_{num}",  51, 100)
                            st.image(
                                _draw_body_overlay(
                                    slide["image"],
                                    top_v/100, bot_v/100, left_v/100, right_v/100,
                                ),
                                use_container_width=True,
                                caption=f"Body: 上{top_v}% 下{bot_v}% 左{left_v}% 右{right_v}%"
                                        + (f"  [{method}]" if method else ""),
                            )
                            if st.button("💾 Body保存", key=f"svbody_{num}", use_container_width=True):
                                pimg = slide["image"].convert("RGB")
                                pw, ph = pimg.size
                                body = pimg.crop((
                                    int(pw * left_v / 100), int(ph * top_v / 100),
                                    int(pw * right_v / 100), int(ph * bot_v / 100),
                                ))
                                fname = f"body_{num:02d}_{slide['safe_title']}.png"
                                out_path = Path(output_dir) / fname
                                _backup_if_exists(out_path)
                                Path(output_dir).mkdir(parents=True, exist_ok=True)
                                body.save(str(out_path))
                                st.success(f"✅ {fname}")

                    # プロンプト修正して再生成
                    with st.expander("✏️ プロンプトを修正して再生成"):
                        edited = st.text_area(
                            "プロンプト",
                            value=st.session_state.edit_prompts.get(num, slide["prompt"]),
                            height=220,
                            key=f"edit_{num}",
                        )
                        if st.button("🔄 修正して再生成", key=f"mod_{num}", use_container_width=True):
                            st.session_state.edit_prompts[num] = edited
                            with st.spinner(f"#{num} 修正生成中..."):
                                img, err = call_gemini(edited, load_system_prompt(), model_name, api_key)
                            slide["image"] = img
                            slide["error"] = err
                            slide["review"] = None
                            st.rerun()

                # ── エラー ────────────────────────────────────────
                elif slide["error"]:
                    st.error(f"❌ {slide['error'][:120]}")
                    with st.expander("✏️ プロンプトを確認・修正"):
                        edited = st.text_area(
                            "プロンプト",
                            value=st.session_state.edit_prompts.get(num, slide["prompt"]),
                            height=180,
                            key=f"edit_err_{num}",
                        )
                        if st.button("🔄 再試行", key=f"retry_{num}", use_container_width=True):
                            st.session_state.edit_prompts[num] = edited
                            slide["error"] = ""
                            with st.spinner(f"#{num} 再試行中..."):
                                img, err = call_gemini(edited, load_system_prompt(), model_name, api_key)
                            slide["image"] = img
                            slide["error"] = err
                            st.rerun()

                # ── 未生成 ────────────────────────────────────────
                else:
                    st.info("⏳ 生成待ち")


    # ── PPT変換 ──────────────────────────────────────────────────────────────
    done_slides_ppt = [s for s in st.session_state.slides if s.get("image")]
    if not done_slides_ppt:
        return

    st.markdown("---")
    st.subheader("📝 PPT変換")

    col_ocr, col_dl = st.columns(2)
    with col_ocr:
        if st.button(
            f"🔍 テキスト抽出（OCR）  {len(done_slides_ppt)}枚",
            disabled=not (done_slides_ppt and anthropic_key),
            use_container_width=True,
            help="Claude Vision でタイトル・リード・ボトムメッセージを読み取ります",
        ):
            prog = st.progress(0, text="OCR中...")
            for i, s in enumerate(done_slides_ppt):
                n = s["num"]
                try:
                    ocr = ocr_slide_zones(s["image"], anthropic_key)
                except Exception as e:
                    ocr = {"title": s["title"], "lead": "", "bottom": ""}
                # session_state に書く（初回のみ。再OCRは「再OCR」ボタンで上書き）
                st.session_state.setdefault(f"ppt_title_{n}", ocr.get("title", ""))
                st.session_state.setdefault(f"ppt_lead_{n}",  ocr.get("lead", ""))
                st.session_state.setdefault(f"ppt_bottom_{n}", ocr.get("bottom", ""))
                prog.progress((i + 1) / len(done_slides_ppt), text=f"OCR {i+1}/{len(done_slides_ppt)}")
            prog.empty()
            st.rerun()

    with col_dl:
        if _PPTX_AVAILABLE:
            try:
                pptx_bytes = build_pptx_bytes(done_slides_ppt)
                has_ocr = any(f"ppt_title_{s['num']}" in st.session_state for s in done_slides_ppt)
                st.download_button(
                    label=f"📊 PPTX 生成・ダウンロード（{len(done_slides_ppt)}枚）",
                    data=pptx_bytes,
                    file_name="output.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    use_container_width=True,
                    help="OCR実行後はOCR結果を使用。未実行はプロンプトから抽出。" if not has_ocr else "OCR結果（下で編集可）を使用します。",
                )
            except Exception as e:
                st.error(f"PPTX 生成エラー: {e}")

    # OCR結果の確認・編集
    ocr_slides = [s for s in done_slides_ppt if f"ppt_title_{s['num']}" in st.session_state]
    if ocr_slides:
        st.markdown("#### 🖊️ テキスト確認・編集")
        st.caption("テキストを修正してから「PPTX 生成・ダウンロード」を押してください。")
        for s in ocr_slides:
            n = s["num"]
            top_v = st.session_state.get(f"stop_{n}", int(_BODY_TOP * 100))
            bot_v = st.session_state.get(f"sbot_{n}", int(_BODY_BOTTOM * 100))

            with st.expander(f"#{n:02d}  {s['title']}", expanded=False):
                col_img, col_txt = st.columns([1, 1])

                with col_img:
                    # Body clip プレビュー
                    lf = st.session_state.get(f"sleft_{n}", 0)
                    rt = st.session_state.get(f"sright_{n}", 100)
                    pimg = s["image"].convert("RGB")
                    pw, ph = pimg.size
                    body_prev = pimg.crop((
                        int(pw * lf / 100), int(ph * top_v / 100),
                        int(pw * rt / 100), int(ph * bot_v / 100),
                    ))
                    st.image(body_prev,
                             caption=f"Body  上{top_v}% 下{bot_v}% 左{lf}% 右{rt}%",
                             use_container_width=True)

                with col_txt:
                    st.text_input("タイトル",         key=f"ppt_title_{n}")
                    st.text_input("リード",            key=f"ppt_lead_{n}")
                    st.text_area("ボトムメッセージ",   key=f"ppt_bottom_{n}", height=72)
                    if st.button("🔍 再OCR", key=f"reocr_{n}", use_container_width=True):
                        if anthropic_key:
                            try:
                                ocr = ocr_slide_zones(s["image"], anthropic_key)
                                st.session_state[f"ppt_title_{n}"]  = ocr.get("title", "")
                                st.session_state[f"ppt_lead_{n}"]   = ocr.get("lead", "")
                                st.session_state[f"ppt_bottom_{n}"] = ocr.get("bottom", "")
                                st.rerun()
                            except Exception as e:
                                st.error(str(e))


if __name__ == "__main__":
    main()
