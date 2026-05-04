from __future__ import annotations

"""
PNG → PPTX 変換スクリプト（Leading Change テンプレート準拠）
=============================================================
・スライドサイズ: 4:3（10" × 7.5"）
・フォント: メイリオ 24pt
・ロゴ・横線・フッター: テンプレート実測値
・ボディクロップ: PNG のコンテンツを自動検出して動的決定
・タイトル: 1行に収まるよう短縮版を使用
・ボトムメッセージ: 中央揃え（1行推奨・2行対応）
"""

import argparse
import io
import re
import sys
from pathlib import Path

try:
    from PIL import Image, ImageDraw
except ImportError:
    sys.exit("Pillow が見つかりません: pip install Pillow")

# body_clipper は同ディレクトリにあるモジュール
sys.path.insert(0, str(Path(__file__).parent))
from body_clipper import clip_body

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Emu, Inches, Pt
except ImportError:
    sys.exit("python-pptx が見つかりません: pip install python-pptx")

# ── パス設定 ─────────────────────────────────────────────────────────────────
_HERE      = Path(__file__).parent
_MARKETING = _HERE.parent
_TEMPLATE  = _HERE / "template.pptx"   # slide_generator/template.pptx（恒久的な場所）


def _detect_latest_seminar() -> Path | None:
    """marketing/ 直下の最新シン仕事術フォルダを返す"""
    import re as _re
    dirs = [
        d for d in _MARKETING.iterdir()
        if d.is_dir() and _re.search(r'シン仕事術\d+', d.name)
    ]
    return max(dirs, key=lambda d: d.stat().st_mtime) if dirs else None


def _resolve_defaults() -> tuple[Path, Path, Path]:
    seminar = _detect_latest_seminar()
    if seminar:
        prompts_candidates = list(seminar.glob("*NanaBanana2プロンプト集.md"))
        prompts = prompts_candidates[0] if prompts_candidates else seminar / "NanaBanana2プロンプト集.md"
        return prompts, seminar / "Output", seminar / "Output" / "output.pptx"
    fallback = _MARKETING / "Output"
    return fallback / "NanaBanana2プロンプト集.md", fallback, fallback / "output.pptx"


_DEFAULT_PROMPTS, _DEFAULT_SLIDES_DIR, _DEFAULT_OUTPUT = _resolve_defaults()

DEFAULT_PROMPTS    = _DEFAULT_PROMPTS
DEFAULT_SLIDES_DIR = _DEFAULT_SLIDES_DIR
DEFAULT_OUTPUT     = _DEFAULT_OUTPUT

# ── カラー ───────────────────────────────────────────────────────────────────
DEEP_NAVY   = RGBColor(0x00, 0x4B, 0x87)
NEAR_BLACK  = RGBColor(0x0D, 0x0D, 0x0D)
ACCENT_BLUE = RGBColor(0x44, 0x72, 0xC4)   # テーマ accent1
PURE_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
MED_GRAY    = RGBColor(0x7F, 0x7F, 0x7F)

# ── スライドサイズ（4:3 実測） ────────────────────────────────────────────────
SW = 9144000   # 10.0 inch EMU
SH = 6858000   # 7.5  inch EMU
SW_IN, SH_IN = 10.0, 7.5

# ── テンプレート実測レイアウト ────────────────────────────────────────────────
# ロゴ
LOGO_L, LOGO_T, LOGO_W, LOGO_H = 0.7992, 0.0170, 0.1732, 0.0684

# 横線（accent1）
LINE_L, LINE_R, LINE_T = 0.0273, 0.9724, 0.1280   # top を少し上に（タイトル1行対応）
LINE_PT = 4.5

# タイトル（1行固定）
TTL_L, TTL_T, TTL_W, TTL_H = 0.0290, 0.0220, 0.7600, 0.0960

# リード（横線直下）24pt × 2行 分を確保
LEAD_L, LEAD_T, LEAD_W, LEAD_H = 0.0302, 0.1360, 0.9450, 0.1300

# ボディ（横線 + リード の下から配置。top は動的調整）
BODY_L = 0.0750
BODY_W = 0.8500

# ボトムメッセージ（中央揃え。top は動的計算）
BTM_L,  BTM_W,  BTM_H  = 0.0302, 0.9450, 0.0900
BTM_T_DEFAULT = 0.8511

# フッター
FTR_L, FTR_T, FTR_W, FTR_H = 0.2768, 0.9462, 0.4492, 0.0532
FTR_TEXT = "Copyright Leading Change . All Right Reserved."

# スライド番号
SN_L, SN_T, SN_W, SN_H = 0.7062, 0.9269, 0.2250, 0.0532

FONT = "メイリオ"
FONT_PT = 24

# ── ユーティリティ ────────────────────────────────────────────────────────────
def _e(pct: float, is_w: bool) -> Emu:
    return Emu(int(pct * (SW if is_w else SH)))


def _add_tb(slide, L, T, W, H, text, pt, bold, color, align=PP_ALIGN.LEFT):
    txBox = slide.shapes.add_textbox(_e(L, True), _e(T, False), _e(W, True), _e(H, False))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = FONT
    run.font.size = Pt(pt)
    run.font.bold = bold
    run.font.color.rgb = color
    return txBox


def _add_img(slide, img: Image.Image, L, T, W, H=None):
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    left, top, width = _e(L, True), _e(T, False), _e(W, True)
    height = _e(H, False) if H else None
    slide.shapes.add_picture(buf, left, top, width, height)


# ── コンテンツ境界の動的検出 ──────────────────────────────────────────────────
def detect_body_bounds(img: Image.Image) -> tuple[int, int]:
    """
    PNG をピクセルスキャンしてボディコンテンツの上下境界を返す。
    - 上: リード終端の直後（白空白を経て最初のボディコンテンツ）
    - 下: ボトムメッセージの直前（最後のボディコンテンツ）
    """
    w, h = img.size
    THRESHOLD = 230
    STEP = max(1, w // 50)   # 全幅を50点サンプリング（小さいテキストも検出）
    ZONE_MIN  = 6   # px 以上のゾーンのみ有効

    # Pillow getpixel は遅いので numpy を使えれば使う
    try:
        import numpy as np
        arr = np.array(img)   # shape (h, w, 3)
        dark = (arr < THRESHOLD).any(axis=2)   # (h, w) bool: いずれかのchが暗い

        def is_content_row(y: int) -> bool:
            return bool(dark[y, ::STEP].any())
    except ImportError:
        def is_content_row(y: int) -> bool:
            return any(
                any(img.getpixel((x, y))[c] < THRESHOLD for c in range(3))
                for x in range(0, w, STEP)
            )

    # コンテンツゾーン検出
    zones: list[tuple[int, int]] = []
    in_zone, z_start = False, 0
    for y in range(h):
        if is_content_row(y) and not in_zone:
            in_zone, z_start = True, y
        elif not is_content_row(y) and in_zone:
            in_zone = False
            if y - z_start >= ZONE_MIN:
                zones.append((z_start, y))
    if in_zone:
        zones.append((z_start, h))

    # ハードリミット: NanaBanana2のボトムメッセージは常に下17%に入る
    BODY_HARD_BOTTOM = int(h * 0.83)
    BODY_HARD_TOP    = int(h * 0.22)

    if not zones:
        return BODY_HARD_TOP, BODY_HARD_BOTTOM

    # 上部 38% 以内のゾーン = タイトル＋リード（ヘッダー）
    header_end = max((e for s, e in zones if e < h * 0.38), default=int(h * 0.28))

    # ボディ上端: ヘッダー直後の最初のコンテンツゾーン開始位置
    PAD = 12
    actual_top = header_end + PAD
    for s, e in zones:
        if s >= header_end and e <= BODY_HARD_BOTTOM:
            actual_top = max(BODY_HARD_TOP, s - PAD)
            break

    # ボディ下端: 常に83%固定（NanaBanana2フッターを除外）
    # ただし、ゾーンがそれより前に終わる場合は実コンテンツ末尾 + テールパディングを使用
    last_body_zone_end = 0
    for s, e in zones:
        if s >= header_end and e <= BODY_HARD_BOTTOM:
            last_body_zone_end = e

    if last_body_zone_end > 0:
        # 実コンテンツ終端から40px余裕を持ってフッター境界まで
        tail_extended = min(last_body_zone_end + 40, BODY_HARD_BOTTOM)
        actual_bottom = tail_extended
    else:
        actual_bottom = BODY_HARD_BOTTOM

    return actual_top, actual_bottom


# ── タイトル短縮 ──────────────────────────────────────────────────────────────
def _display_width(text: str) -> float:
    """日本語/CJK=2, ASCII=1 の表示幅概算"""
    w = 0
    for c in text:
        w += 2 if ord(c) > 0x7F else 1
    return w


def shorten_title(long_title: str, short_title: str, max_width: float = 38) -> str:
    """
    1行に収まるタイトルを返す。
    long_title が max_width 以内なら long_title を使用。
    超える場合は short_title を使用（それでも超える場合は末尾を省略）。
    """
    if _display_width(long_title) <= max_width:
        return long_title

    # short_title を使用（アンダースコアをスペースに変換）
    cleaned = short_title.replace("_", " ").replace("（第", " 第").strip()
    if _display_width(cleaned) <= max_width:
        return cleaned

    # どうしても長い場合は short を省略して末尾に…
    chars = []
    w = 0
    for c in cleaned:
        cw = 2 if ord(c) > 0x7F else 1
        if w + cw > max_width - 2:
            break
        chars.append(c)
        w += cw
    return "".join(chars) + "…"


# ── リード文の改行調整 ────────────────────────────────────────────────────────
def wrap_lead(text: str, max_chars_per_line: int = 38) -> str:
    """
    リード文を読みやすい位置で改行する。
    句読点（。、）や接続詞の直前で改行する。
    """
    if _display_width(text) <= max_chars_per_line:
        return text

    # 既に改行が含まれていればそのまま
    if "\n" in text:
        return text

    # 句読点後に改行を試みる
    BREAK_AFTER  = ['。', '、', '。\n', '─', '──']
    BREAK_BEFORE = ['でも', 'しかし', 'なぜなら', 'そして', 'ただし', 'だから', 'なので']

    # 前半MAX_CHARS分を探す
    half = max_chars_per_line
    best_break = -1

    # 句読点の後で切る
    w = 0
    for i, c in enumerate(text):
        w += 2 if ord(c) > 0x7F else 1
        if w > half * 0.5 and c in ['。', '、', '─']:
            best_break = i + 1

    if best_break > 0:
        return text[:best_break] + "\n" + text[best_break:]

    # スペース or 接続詞の前で切る
    for kw in BREAK_BEFORE:
        idx = text.find(kw)
        if idx > 5:
            return text[:idx] + "\n" + text[idx:]

    return text   # 切れない場合はそのまま（pptxが折り返し）


# ── プロンプト解析 ────────────────────────────────────────────────────────────
def parse_prompts(md_path: Path) -> dict[int, dict]:
    text = md_path.read_text(encoding="utf-8")
    blocks = re.split(r"(?=\*\*Slide #:\*\*\s*\d+)", text)
    slides: dict[int, dict] = {}

    for block in blocks:
        m = re.search(r"\*\*Slide #:\*\*\s*(\d+)", block)
        if not m:
            continue
        num = int(m.group(1))

        # **Title (Topic):** (短縮版・ファイル名用)
        tm = re.search(r"\*\*Title \(Topic\):\*\*\s*(.+)", block)
        short_title = tm.group(1).strip() if tm else ""

        slides[num] = {
            "title_long":  _extract_section(block, "スライドタイトル"),
            "title_short": short_title,
            "lead":        _extract_section(block, "リード"),
            "bottom":      _extract_section(block, r"ボトムメッセージ[^#\n]*"),
        }
    return slides


def _extract_section(block: str, section_name: str) -> str:
    m = re.search(rf"#\s+{section_name}\s*\n(.*?)(?=\n#|\Z)", block, re.DOTALL)
    if not m:
        return ""
    lines = []
    for line in m.group(1).splitlines():
        s = line.strip()
        if not s or s.startswith("⚠️") or s.startswith("[") or s.startswith("#"):
            break
        lines.append(s)
    return "\n".join(lines)


def apply_bottom_fade(img: Image.Image, fade_pct: float = 0.10) -> Image.Image:
    """
    ボディ画像の最下部にホワイトフェードを適用。
    NanaBanana2が埋め込んだフッターテキストを自然に隠す。
    """
    try:
        import numpy as np
        arr = np.array(img).astype(np.float32)
        h = arr.shape[0]
        fade_h = max(12, int(h * fade_pct))
        alpha = np.linspace(0.0, 1.0, fade_h, dtype=np.float32)[:, np.newaxis, np.newaxis]
        arr[-fade_h:] = arr[-fade_h:] * (1 - alpha) + 255.0 * alpha
        return Image.fromarray(arr.astype(np.uint8))
    except ImportError:
        return img


def find_png(slides_dir: Path, slide_num: int) -> Path | None:
    for pat in [f"slide_{slide_num}_*.png", f"slide_{slide_num}.png"]:
        hits = list(slides_dir.glob(pat))
        if hits:
            return hits[0]
    return None


def _extract_logo(template_path: Path) -> tuple[bytes | None, str]:
    try:
        prs = Presentation(str(template_path))
        for shape in prs.slides[0].shapes:
            if shape.shape_type == 13 and shape.width.inches < 2.5:
                return shape.image.blob, shape.image.ext
    except Exception as e:
        print(f"  [WARN] ロゴ抽出失敗: {e}")
    return None, "png"


# ── スライドビルド ────────────────────────────────────────────────────────────
def build_slide(prs, png: Image.Image,
                title_long: str, title_short: str,
                lead: str, bottom: str,
                slide_num: int,
                logo_blob: bytes | None, logo_ext: str):

    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # 白背景
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = PURE_WHITE

    # ── タイトル（1行・メイリオ24pt・太字・黒）──────────────────────────────
    display_title = shorten_title(title_long, title_short, max_width=38)
    _add_tb(slide, TTL_L, TTL_T, TTL_W, TTL_H,
            display_title, FONT_PT, True, NEAR_BLACK)

    # ── 横線 ──────────────────────────────────────────────────────────────
    x1 = _e(LINE_L, True)
    y0 = _e(LINE_T, False)
    x2 = _e(LINE_R, True)
    conn = slide.shapes.add_connector(1, x1, y0, x2, y0)
    conn.line.color.rgb = ACCENT_BLUE
    conn.line.width = Pt(LINE_PT)

    # ── リード（横線直下・24pt・通常・黒） ──────────────────────────────────
    if lead:
        lead_text = wrap_lead(lead.split("\n")[0])  # 最初の段落のみ・改行調整
        _add_tb(slide, LEAD_L, LEAD_T, LEAD_W, LEAD_H,
                lead_text, FONT_PT, False, NEAR_BLACK)

    # ── ボディ画像（ホワイトバンド検出クロップ） ─────────────────────────────
    clip_result = clip_body(png)
    body_crop = clip_result.image

    # PPTX内の配置: 横線+リード の下から
    # body_top_pct: リード終端 + 余白
    body_pptx_top = LEAD_T + LEAD_H + 0.012   # リード下端 + 余白

    # 幅=85%で配置し、高さはアスペクト比で自動決定
    body_w_inch = BODY_W * SW_IN          # 8.5"
    body_h_inch = body_w_inch * body_crop.height / body_crop.width
    body_h_pct  = body_h_inch / SH_IN

    _add_img(slide, body_crop, BODY_L, body_pptx_top, BODY_W)
    body_bottom_pct = body_pptx_top + body_h_pct

    # ── ボトムメッセージ（中央揃え・Deep Navy・太字） ─────────────────────────
    if bottom:
        btm_text = bottom.split("\n")[0]  # 1行目のみ（長ければpptxが折り返し）

        # 2行になるか推定（幅=94.5%=9.45"で 24ptメイリオ約38文字/行）
        est_lines = max(1, int(_display_width(btm_text) / 38 + 0.9))
        btm_h   = BTM_H * est_lines + 0.010

        # 位置: ボディ下端 + 余白（動的配置）
        gap = 0.040   # ボディとボトムの間隔
        btm_top = body_bottom_pct + gap

        # 紙からはみ出す場合は上に詰める
        if btm_top + btm_h > 0.930:
            btm_top = 0.930 - btm_h

        _add_tb(slide, BTM_L, btm_top, BTM_W, btm_h,
                btm_text, FONT_PT, True, DEEP_NAVY,
                align=PP_ALIGN.CENTER)

    # ── ロゴ（右上） ──────────────────────────────────────────────────────
    if logo_blob:
        buf = io.BytesIO(logo_blob)
        slide.shapes.add_picture(buf,
            _e(LOGO_L, True), _e(LOGO_T, False),
            _e(LOGO_W, True), _e(LOGO_H, False))

    # ── フッター ──────────────────────────────────────────────────────────
    _add_tb(slide, FTR_L, FTR_T, FTR_W, FTR_H,
            FTR_TEXT, 8, False, MED_GRAY, align=PP_ALIGN.CENTER)

    # ── スライド番号 ───────────────────────────────────────────────────────
    _add_tb(slide, SN_L, SN_T, SN_W, SN_H,
            str(slide_num), 9, False, MED_GRAY, align=PP_ALIGN.RIGHT)


# ── PPTX 生成 ────────────────────────────────────────────────────────────────
def build_pptx(slides_data, slides_dir, output_path, template_path, slide_nums=None):
    logo_blob, logo_ext = _extract_logo(template_path)
    status = f"{len(logo_blob)} bytes (.{logo_ext})" if logo_blob else "なし"
    print(f"  ロゴ: {status}")

    prs = Presentation()
    prs.slide_width  = Emu(SW)
    prs.slide_height = Emu(SH)

    targets  = sorted(slide_nums or slides_data.keys())
    done, skipped = [], []

    for num in targets:
        png_path = find_png(slides_dir, num)
        if not png_path:
            print(f"  [SKIP] slide_{num}: PNG なし")
            skipped.append(num)
            continue

        d = slides_data.get(num, {})
        png = Image.open(png_path).convert("RGB")

        # クロップ境界を確認（事前ログ）
        _clip = clip_body(png_path)
        print(f"  [OK] slide_{num}: crop {_clip.top_pct*100:.0f}%-{_clip.bottom_pct*100:.0f}% "
              f"[{_clip.method}] "
              f"title='{shorten_title(d.get('title_long',''), d.get('title_short',''))[:28]}'")

        build_slide(prs, png,
                    d.get("title_long", ""), d.get("title_short", ""),
                    d.get("lead", ""), d.get("bottom", ""),
                    num, logo_blob, logo_ext)
        done.append(num)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    if output_path.exists():
        old_dir = output_path.parent / "OldFiles"
        old_dir.mkdir(parents=True, exist_ok=True)
        output_path.rename(old_dir / output_path.name)
        print(f"  [BACKUP] 既存ファイルを OldFiles/ へ移動: {output_path.name}")
    prs.save(str(output_path))
    return done, skipped


# ── デバッグ：クロップ境界を可視化 ─────────────────────────────────────────
def save_debug(png_path: Path, out_path: Path):
    from body_clipper import save_debug_image
    result = save_debug_image(png_path, out_path.parent)
    print(f"  デバッグ: {result}")


# ── レンダリング（QuickLook） ────────────────────────────────────────────────
def render_preview(pptx_path: Path) -> Path | None:
    import subprocess, glob as _glob
    subprocess.run(["qlmanage", "-t", "-s", "1920", "-o", "/tmp/", str(pptx_path)],
                   capture_output=True)
    hits = _glob.glob(f"/tmp/{pptx_path.name}*.png")
    return Path(hits[0]) if hits else None


# ── CLI ──────────────────────────────────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--prompts",    "-p", type=Path, default=DEFAULT_PROMPTS)
    ap.add_argument("--slides_dir", "-s", type=Path, default=DEFAULT_SLIDES_DIR)
    ap.add_argument("--output",     "-o", type=Path, default=DEFAULT_OUTPUT)
    ap.add_argument("--template",   "-t", type=Path, default=_TEMPLATE)
    ap.add_argument("--slide_nums", "-n", type=int, nargs="*")
    ap.add_argument("--preview",    action="store_true")
    ap.add_argument("--debug",      action="store_true")
    args = ap.parse_args()

    print(f"プロンプト解析: {args.prompts}")
    data = parse_prompts(args.prompts)
    print(f"  → {len(data)} スライド")

    if args.debug and args.slide_nums:
        for num in args.slide_nums:
            p = find_png(args.slides_dir, num)
            if p:
                save_debug(p, args.slides_dir.parent / f"debug_{num}.png")

    print("\nPPTX 生成:")
    done, skipped = build_pptx(data, args.slides_dir, args.output,
                                args.template, args.slide_nums)
    print(f"\n✅ 完了: {len(done)} スライド → {args.output}")
    if skipped:
        print(f"   スキップ: {skipped}")

    if args.preview:
        thumb = render_preview(args.output)
        if thumb:
            print(f"   プレビュー: {thumb}")


if __name__ == "__main__":
    main()
