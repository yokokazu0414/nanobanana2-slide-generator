"""
body_clipper.py — PNG から Body ゾーンをホワイトバンド検出でクリッピングする

NanaBanana2 が生成したスライド PNG から、Header / Body / Footer 境界を
連続する白行（ホワイトバンド）で検出し、Body 部分を正確に切り出す。

モジュール用途:
    from body_clipper import clip_body
    result = clip_body("slide_18.png")
    result.image.save("body_18.png")
    print(f"{result.top_pct*100:.1f}% – {result.bottom_pct*100:.1f}%  [{result.method}]")

CLI デバッグ用途:
    python body_clipper.py slide_18.png --debug --output /tmp/
    python body_clipper.py slides/ --debug --output /tmp/  # フォルダ内全PNG
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import NamedTuple

try:
    import numpy as np
    HAS_NUMPY = True
except ImportError:
    HAS_NUMPY = False

try:
    from PIL import Image, ImageDraw
except ImportError:
    sys.exit("Pillow が必要です: pip install Pillow")


# ══════════════════════════════════════════════════════════════════
# レイアウト定数（NanaBanana2 の Deck Overview 指示と一致させること）
#
# NanaBanana2 への指示ゾーン（1376×768px 前提）:
#   Logo   :  0–5%  (  0– 38px)  ロゴのみ
#   Title  :  5–22% ( 38–169px)  スライドタイトル
#   Lead   : 22–32% (169–246px)  リードテキスト
#   Body   : 32–82% (246–630px)  ← ここをクリッピング対象とする
#   Bottom : 82–95% (630–730px)  ボトムメッセージ
#   Footer : 95–100%(730–768px)  空白（PPTXフッター用）
# ══════════════════════════════════════════════════════════════════

# ヘッダーゾーン検索範囲（タイトル行・リード行を含む）
# Body上端の白帯（Lead–Body境界）を探す
HEADER_SEARCH_TOP    = 0.12   # ロゴ領域を除いた上端
HEADER_SEARCH_BOTTOM = 0.45   # ヘッダーがここより下に伸びることはない（Lead終端=32%）

# フッターゾーン検索範囲（Body下端の白帯）
# Body下端の白帯（Body–Bottom境界）を探す
# 注: 0.55 では Body 内の要素間白スペースを誤検出するため 0.73 に引き上げ
FOOTER_SEARCH_TOP    = 0.73   # Body–Bottom境界は実測で73%以上に出現
FOOTER_SEARCH_BOTTOM = 0.95   # ページ末尾のノイズを除く

# フォールバック（白バンドが検出できない場合）
FALLBACK_TOP    = 0.32   # Deck Overview 仕様の Body 開始位置
FALLBACK_BOTTOM = 0.82

# Body 上端の最小値（Title-Lead 境界を誤検出しても Lead ゾーンにはみ出さないよう制限）
BODY_MIN_START  = 0.30

# ホワイトバンド検出パラメータ
WHITE_ROW_THRESHOLD = 0.88   # 1行のうち何割以上が白なら「白行」か
WHITE_BAND_MIN_PX   = 6      # 何px以上連続した白行を「白バンド」と見なすか

# ピクセル明度閾値（DARK_THRESHOLD 未満 = コンテンツあり）
DARK_THRESHOLD = 235

# ホワイトフェード（ボディ下端のフッターテキスト隠し）
FADE_PCT = 0.08


# ══════════════════════════════════════════════════════════════════
# 戻り値型
# ══════════════════════════════════════════════════════════════════

class ClipResult(NamedTuple):
    image:      Image.Image
    top_pct:    float   # 元 PNG 高さに対する切り出し開始位置
    bottom_pct: float   # 元 PNG 高さに対する切り出し終了位置
    top_px:     int     # 同上（ピクセル）
    bottom_px:  int     # 同上（ピクセル）
    method:     str     # 検出方法ラベル


# ══════════════════════════════════════════════════════════════════
# ホワイトバンド検出
# ══════════════════════════════════════════════════════════════════

def _white_ratio_per_row(arr: "np.ndarray") -> "np.ndarray":
    """各行の「白ピクセル率」を返す。shape: (h,) float"""
    is_white = (arr >= DARK_THRESHOLD).all(axis=2)   # (h, w) bool
    return is_white.mean(axis=1)                      # (h,)   float


def _find_last_white_band(
    white_ratio: "np.ndarray",
    zone_top_px: int,
    zone_bottom_px: int,
) -> tuple[int, int] | None:
    """
    指定ゾーン内で「最後に現れる白バンド」の (start, end) を返す。
    白バンド = WHITE_BAND_MIN_PX px 以上の連続白行。
    見つからない場合は None。
    """
    last_band: tuple[int, int] | None = None
    in_white = False
    band_start = 0

    for y in range(zone_top_px, zone_bottom_px):
        is_w = white_ratio[y] >= WHITE_ROW_THRESHOLD
        if is_w and not in_white:
            in_white = True
            band_start = y
        elif not is_w and in_white:
            in_white = False
            if (y - band_start) >= WHITE_BAND_MIN_PX:
                last_band = (band_start, y)

    # ゾーン終端まで白バンドが続いていた場合
    if in_white and (zone_bottom_px - band_start) >= WHITE_BAND_MIN_PX:
        last_band = (band_start, zone_bottom_px)

    return last_band


def _find_first_white_band(
    white_ratio: "np.ndarray",
    zone_top_px: int,
    zone_bottom_px: int,
) -> tuple[int, int] | None:
    """
    指定ゾーン内で「最初に現れる白バンド」の (start, end) を返す。
    見つからない場合は None。
    """
    in_white = False
    band_start = 0

    for y in range(zone_top_px, zone_bottom_px):
        is_w = white_ratio[y] >= WHITE_ROW_THRESHOLD
        if is_w and not in_white:
            in_white = True
            band_start = y
        elif not is_w and in_white:
            in_white = False
            if (y - band_start) >= WHITE_BAND_MIN_PX:
                return (band_start, y)

    if in_white and (zone_bottom_px - band_start) >= WHITE_BAND_MIN_PX:
        return (band_start, zone_bottom_px)

    return None


# ══════════════════════════════════════════════════════════════════
# ホワイトフェード
# ══════════════════════════════════════════════════════════════════

def _apply_bottom_fade(img: Image.Image, fade_pct: float = FADE_PCT) -> Image.Image:
    """ボディ画像下部にホワイトフェードを適用（NanaBanana2 フッターテキスト隠し）"""
    if not HAS_NUMPY:
        return img
    arr = np.array(img).astype(np.float32)
    h = arr.shape[0]
    fade_h = max(12, int(h * fade_pct))
    alpha = np.linspace(0.0, 1.0, fade_h, dtype=np.float32)[:, np.newaxis, np.newaxis]
    arr[-fade_h:] = arr[-fade_h:] * (1 - alpha) + 255.0 * alpha
    return Image.fromarray(arr.astype(np.uint8))


# ══════════════════════════════════════════════════════════════════
# メイン関数：clip_body
# ══════════════════════════════════════════════════════════════════

def clip_body(
    source: "Path | str | Image.Image",
    apply_fade: bool = True,
    fallback_top: float = FALLBACK_TOP,
    fallback_bottom: float = FALLBACK_BOTTOM,
) -> ClipResult:
    """
    PNG ファイル（または PIL Image）からボディゾーンをクリッピングして ClipResult を返す。

    アルゴリズム:
      1. ヘッダーゾーン (12–45%) 内で最後の白バンドを検出
         → その終端 = ボディ開始位置
      2. フッターゾーン (55–95%) 内で最初の白バンドを検出
         → その開始位置 = ボディ終了位置
      3. どちらも検出できない場合はフォールバック値を使用

    Parameters
    ----------
    source      : 入力 PNG パス（Path/str）または PIL Image オブジェクト
    apply_fade  : True の場合、下部にホワイトフェードを適用
    fallback_top    : 白バンド未検出時のトップ位置（0〜1）
    fallback_bottom : 白バンド未検出時のボトム位置（0〜1）
    """
    if isinstance(source, Image.Image):
        img = source.convert("RGB")
    else:
        img = Image.open(str(source)).convert("RGB")
    w, h = img.size

    if not HAS_NUMPY:
        # numpy なしのフォールバック
        top_px    = int(h * fallback_top)
        bottom_px = int(h * fallback_bottom)
        method    = "fallback(no-numpy)"
    else:
        arr = np.array(img)
        white_ratio = _white_ratio_per_row(arr)

        h_top    = int(h * HEADER_SEARCH_TOP)
        h_bottom = int(h * HEADER_SEARCH_BOTTOM)
        f_top    = int(h * FOOTER_SEARCH_TOP)
        f_bottom = int(h * FOOTER_SEARCH_BOTTOM)

        # ① ヘッダー終端 = ヘッダーゾーン内の最後の白バンドの END
        header_band = _find_last_white_band(white_ratio, h_top, h_bottom)
        if header_band:
            top_px = max(header_band[1], int(h * BODY_MIN_START))  # 最小 30%
            header_ok = True
        else:
            top_px = int(h * fallback_top)
            header_ok = False

        # ② フッター開始 = フッターゾーン内の最初の白バンドの START
        footer_band = _find_first_white_band(white_ratio, f_top, f_bottom)
        if footer_band:
            bottom_px = footer_band[0]   # 白バンド先頭 → ボディ終了
            footer_ok = True
        else:
            bottom_px = int(h * fallback_bottom)
            footer_ok = False

        # 最低限の高さを保証
        min_body_px = int(h * 0.20)
        if (bottom_px - top_px) < min_body_px:
            top_px    = int(h * fallback_top)
            bottom_px = int(h * fallback_bottom)
            header_ok = footer_ok = False

        method = {
            (True,  True ): "whiteBand",
            (True,  False): "whiteBand+fallbackBottom",
            (False, True ): "fallbackTop+whiteBand",
            (False, False): "fallback",
        }[(header_ok, footer_ok)]

    # クロップ
    body = img.crop((0, top_px, w, bottom_px))
    if apply_fade:
        body = _apply_bottom_fade(body)

    return ClipResult(
        image      = body,
        top_pct    = top_px / h,
        bottom_pct = bottom_px / h,
        top_px     = top_px,
        bottom_px  = bottom_px,
        method     = method,
    )


# ══════════════════════════════════════════════════════════════════
# デバッグ：境界を可視化した PNG を保存
# ══════════════════════════════════════════════════════════════════

def save_debug_image(png_path: Path, out_dir: Path) -> Path:
    """
    元PNG に検出境界・ゾーンを重ねたデバッグ画像を out_dir に保存する。
    白バンドの位置も可視化する。
    """
    img = Image.open(str(png_path)).convert("RGBA")
    w, h = img.size
    result = clip_body(png_path, apply_fade=False)

    draw = ImageDraw.Draw(img, "RGBA")

    # ゾーン定義（塗り）
    zones = [
        (0,              int(h * HEADER_SEARCH_TOP),    (200, 200, 200, 40), "ロゴ除外"),
        (int(h * HEADER_SEARCH_TOP),  int(h * HEADER_SEARCH_BOTTOM), (255, 200, 100, 40), "ヘッダー検索"),
        (result.top_px,  result.bottom_px,               (100, 200, 100, 40), "BODY"),
        (int(h * FOOTER_SEARCH_TOP),  int(h * FOOTER_SEARCH_BOTTOM), (100, 180, 255, 40), "フッター検索"),
        (result.bottom_px, h,                             (200, 180, 255, 40), "フッター以降"),
    ]
    for y0, y1, color, _ in zones:
        if y0 < y1:
            draw.rectangle([0, y0, w, y1], fill=color)

    # 境界線
    draw.line([(0, result.top_px),    (w, result.top_px)],    fill=(255, 80, 0, 255),  width=3)
    draw.line([(0, result.bottom_px), (w, result.bottom_px)], fill=(0, 160, 0, 255),  width=3)

    # ラベル
    label_top    = f"BODY TOP    {result.top_px}px = {result.top_pct*100:.1f}%"
    label_bottom = f"BODY BOTTOM {result.bottom_px}px = {result.bottom_pct*100:.1f}%"
    label_method = f"method: {result.method}"
    draw.text((8, result.top_px + 4),      label_top,    fill=(200, 60, 0, 255))
    draw.text((8, result.bottom_px - 22),  label_bottom, fill=(0, 130, 0, 255))
    draw.text((8, h - 30),                 label_method, fill=(80, 80, 80, 255))

    # ホワイトバンドの位置も可視化（numpy がある場合）
    if HAS_NUMPY:
        arr = np.array(img.convert("RGB"))
        white_ratio = _white_ratio_per_row(arr)
        for y in range(h):
            if white_ratio[y] >= WHITE_ROW_THRESHOLD:
                draw.line([(w - 20, y), (w, y)], fill=(0, 0, 255, 180), width=1)

    out_path = out_dir / f"debug_{png_path.stem}.png"
    img.convert("RGB").save(str(out_path))
    return out_path


# ══════════════════════════════════════════════════════════════════
# CLI
# ══════════════════════════════════════════════════════════════════

def main():
    ap = argparse.ArgumentParser(description="PNG から Body をホワイトバンド検出でクリッピングする")
    ap.add_argument("input", type=Path, help="PNG ファイル、またはPNGを含むフォルダ")
    ap.add_argument("--output", "-o", type=Path, default=Path("."),
                    help="出力先ディレクトリ（デフォルト: カレントディレクトリ）")
    ap.add_argument("--debug", "-d", action="store_true",
                    help="境界可視化デバッグ画像も出力する")
    ap.add_argument("--no-fade", action="store_true",
                    help="ホワイトフェードを適用しない")
    args = ap.parse_args()

    # 入力ファイルリスト
    if args.input.is_dir():
        png_files = sorted(args.input.glob("slide_*.png"))
    elif args.input.suffix.lower() == ".png":
        png_files = [args.input]
    else:
        sys.exit(f"PNG ファイルまたはフォルダを指定してください: {args.input}")

    if not png_files:
        sys.exit(f"PNG ファイルが見つかりません: {args.input}")

    args.output.mkdir(parents=True, exist_ok=True)

    print(f"{'ファイル':<35} {'TOP':>7} {'BOTTOM':>7}  {'方法'}")
    print("-" * 65)

    for png_path in png_files:
        result = clip_body(png_path, apply_fade=not args.no_fade)
        body_out = args.output / f"body_{png_path.stem}.png"
        result.image.save(str(body_out))

        print(f"{png_path.name:<35} {result.top_pct*100:>6.1f}%  {result.bottom_pct*100:>6.1f}%  {result.method}")

        if args.debug:
            dbg = save_debug_image(png_path, args.output)
            print(f"  → デバッグ: {dbg.name}")

    print(f"\n✅ {len(png_files)} 枚を {args.output} に出力しました。")


if __name__ == "__main__":
    main()
