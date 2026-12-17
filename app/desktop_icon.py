from __future__ import annotations

import math
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont, ImageOps

from app.config import BASE_DIR

ASSETS_DIR = BASE_DIR / "assets"
STATIC_DIR = BASE_DIR / "static"
ICO_PATH = ASSETS_DIR / "khoai.ico"
MASCOT_PNG_PATH = STATIC_DIR / "mascot_logo.png"

# Màu khóa trong suốt (chroma key) cho cửa sổ nổi Tkinter trên Windows
TRANSPARENT_KEY = "#010203"
TRANSPARENT_RGB = (1, 2, 3)


def _lerp_color(c1: tuple[int, int, int], c2: tuple[int, int, int], t: float) -> tuple[int, int, int]:
    t = max(0.0, min(1.0, t))
    return (
        int(c1[0] + (c2[0] - c1[0]) * t),
        int(c1[1] + (c2[1] - c1[1]) * t),
        int(c1[2] + (c2[2] - c1[2]) * t),
    )


def _draw_gradient_circle(size: int, stops: list[tuple[int, int, int]]) -> Image.Image:
    """Tạo hình tròn chuyển sắc chéo trẻ trung (Violet -> Cyan -> Mint hoặc Pink -> Violet -> Cyan)."""
    grad = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    px = grad.load()
    denom = max(1.0, float(size * 1.4))
    for y in range(size):
        for x in range(size):
            t = (x * 0.65 + y * 0.75) / denom
            if len(stops) >= 3:
                if t < 0.5:
                    r, g, b = _lerp_color(stops[0], stops[1], t * 2.0)
                else:
                    r, g, b = _lerp_color(stops[1], stops[2], (t - 0.5) * 2.0)
            else:
                r, g, b = _lerp_color(stops[0], stops[-1], t)
            px[x, y] = (r, g, b, 255)

    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).ellipse([0, 0, size - 1, size - 1], fill=255)
    out = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    out.paste(grad, (0, 0), mask)
    return out


def _draw_vector_chibi_bot_fallback(size: int) -> Image.Image:
    """Vẽ Mascot Robot Chibi trẻ trung dự phòng nếu chưa có file ảnh PNG 3D."""
    bg = _draw_gradient_circle(size, [(99, 102, 241), (6, 182, 212), (16, 185, 129)])
    draw = ImageDraw.Draw(bg)

    cx, cy = size // 2, int(size * 0.54)
    head_w, head_h = int(size * 0.54), int(size * 0.44)
    hx0, hy0 = cx - head_w // 2, cy - head_h // 2
    hx1, hy1 = cx + head_w // 2, cy + head_h // 2

    # Tai nghe 2 bên màu xanh cyan trẻ trung
    ear_w, ear_h = int(size * 0.08), int(size * 0.18)
    draw.rounded_rectangle([hx0 - ear_w + 4, cy - ear_h // 2, hx0 + 6, cy + ear_h // 2], radius=ear_w // 2, fill=(56, 189, 248, 255))
    draw.rounded_rectangle([hx1 - 6, cy - ear_h // 2, hx1 + ear_w - 4, cy + ear_h // 2], radius=ear_w // 2, fill=(56, 189, 248, 255))

    # Đầu robot trắng bo tròn
    draw.rounded_rectangle([hx0, hy0, hx1, hy1], radius=int(size * 0.16), fill=(248, 250, 252, 255))

    # Màn hình mặt kính tối (Visor)
    vx0, vy0 = hx0 + int(head_w * 0.12), hy0 + int(head_h * 0.24)
    vx1, vy1 = hx1 - int(head_w * 0.12), hy1 - int(head_h * 0.16)
    draw.rounded_rectangle([vx0, vy0, vx1, vy1], radius=int(size * 0.10), fill=(15, 23, 42, 255))

    # Đôi mắt cười phát sáng Cyan dễ thương (^ ^)
    eye_r = int(size * 0.055)
    ey = (vy0 + vy1) // 2 - int(size * 0.01)
    ex_l = cx - int(head_w * 0.16)
    ex_r = cx + int(head_w * 0.16)
    eye_stroke = max(4, int(size * 0.032))
    draw.arc([ex_l - eye_r, ey - eye_r, ex_l + eye_r, ey + eye_r], start=200, end=340, fill=(56, 239, 255, 255), width=eye_stroke)
    draw.arc([ex_r - eye_r, ey - eye_r, ex_r + eye_r, ey + eye_r], start=200, end=340, fill=(56, 239, 255, 255), width=eye_stroke)

    # Nụ cười nhỏ phát sáng ở giữa
    sm_r = int(size * 0.04)
    draw.arc([cx - sm_r, ey + int(size * 0.01), cx + sm_r, ey + int(size * 0.07)], start=20, end=160, fill=(110, 231, 183, 255), width=max(3, eye_stroke - 2))

    # Mũ bảo hộ / Nón thông minh vàng tươi trẻ trung phía trên đầu
    cap_y0 = hy0 - int(size * 0.10)
    cap_y1 = hy0 + int(size * 0.16)
    draw.pieslice([hx0 + int(head_w * 0.04), cap_y0, hx1 - int(head_w * 0.04), cap_y1], start=180, end=360, fill=(250, 204, 21, 255))
    draw.rounded_rectangle(
        [hx0 - int(size * 0.02), hy0 + int(size * 0.01), hx1 + int(size * 0.02), hy0 + int(size * 0.065)],
        radius=int(size * 0.03),
        fill=(245, 158, 11, 255),
    )
    return bg


def _load_mascot_circle(inner_size: int, hover: bool = False) -> Image.Image:
    """Đọc ảnh Mascot 3D (nếu có) và cắt tròn sắc nét; khi hover phóng nhẹ tạo hiệu ứng sống động."""
    if MASCOT_PNG_PATH.exists():
        try:
            src = Image.open(MASCOT_PNG_PATH).convert("RGBA")
            w, h = src.size
            side = min(w, h)
            crop_side = int(side * (0.74 if hover else 0.80))
            left = (w - crop_side) // 2
            top = max(0, int((h - crop_side) * 0.30))
            cropped = src.crop((left, top, left + crop_side, top + crop_side))
            resized = cropped.resize((inner_size, inner_size), Image.Resampling.LANCZOS)

            mask = Image.new("L", (inner_size, inner_size), 0)
            ImageDraw.Draw(mask).ellipse([0, 0, inner_size - 1, inner_size - 1], fill=255)
            out = Image.new("RGBA", (inner_size, inner_size), (0, 0, 0, 0))
            out.paste(resized, (0, 0), mask)
            return out
        except Exception:
            pass
    return _draw_vector_chibi_bot_fallback(inner_size)


# Viền ngoài mảnh trung tính (giúp mép tròn mịn trên mọi hình nền)
OUTLINE_RGB = (203, 213, 225)


def _ring_color(hover: bool, thinking: bool) -> tuple[int, int, int]:
    if thinking:
        return (245, 158, 11)  # amber khi đang suy nghĩ
    if hover:
        return (37, 99, 235)  # xanh dương khi rê chuột
    return (255, 255, 255)  # trắng tinh gọn mặc định


def _compose_medal_art(size: int, hover: bool = False, thinking: bool = False) -> Image.Image:
    """Logo tròn tối giản: viền ngoài xám mảnh + vòng trắng (hoặc màu trạng thái) + Mascot."""
    canvas = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(canvas)
    pad = int(size * 0.03)
    d = size - pad * 2

    outline_w = max(2, int(size * 0.012))
    ring_w = max(3, int(size * 0.035))

    # 1. Viền ngoài xám nhạt
    draw.ellipse([pad, pad, pad + d - 1, pad + d - 1], fill=OUTLINE_RGB + (255,))
    # 2. Vòng trạng thái
    r0 = pad + outline_w
    rd = d - outline_w * 2
    draw.ellipse([r0, r0, r0 + rd - 1, r0 + rd - 1], fill=_ring_color(hover, thinking) + (255,))
    # 3. Mascot
    m0 = r0 + ring_w
    md = rd - ring_w * 2
    mascot = _load_mascot_circle(md, hover=hover)
    canvas.paste(mascot, (m0, m0), mascot)
    return canvas


def build_bubble_frame(
    target_size: int = 74,
    badge_count: int = 0,
    hover: bool = False,
    thinking: bool = False,
) -> Image.Image:
    """Tạo ảnh RGB khớp màu trong suốt TRANSPARENT_KEY để hiển thị bong bóng Mascot tròn mịn trên Windows."""
    scale = 4
    hi_size = target_size * scale
    art = _compose_medal_art(hi_size, hover=hover, thinking=thinking)
    draw = ImageDraw.Draw(art)

    # Chấm trạng thái nhỏ gọn ở góc dưới phải
    dot_r = int(hi_size * 0.07)
    dx = hi_size - int(hi_size * 0.16)
    dy = hi_size - int(hi_size * 0.16)
    border_w = max(4, int(hi_size * 0.025))
    draw.ellipse([dx - dot_r - border_w, dy - dot_r - border_w, dx + dot_r + border_w, dy + dot_r + border_w], fill=(255, 255, 255, 255))
    dot_fill = (245, 158, 11, 255) if thinking else (16, 185, 129, 255)
    draw.ellipse([dx - dot_r, dy - dot_r, dx + dot_r, dy + dot_r], fill=dot_fill)

    # Huy hiệu số cảnh báo ở góc trên phải
    if badge_count > 0:
        b_rad = int(hi_size * 0.12)
        bx = hi_size - int(hi_size * 0.16)
        by = int(hi_size * 0.16)
        draw.ellipse(
            [bx - b_rad - border_w, by - b_rad - border_w, bx + b_rad + border_w, by + b_rad + border_w],
            fill=(255, 255, 255, 255),
        )
        draw.ellipse(
            [bx - b_rad, by - b_rad, bx + b_rad, by + b_rad],
            fill=(220, 38, 38, 255),
        )
        label = "9+" if badge_count > 9 else str(badge_count)
        font_px = int(b_rad * 1.15)
        try:
            font = ImageFont.truetype("segoeuib.ttf", font_px)
        except Exception:
            try:
                font = ImageFont.truetype("segoeui.ttf", font_px)
            except Exception:
                font = ImageFont.load_default()
        bbox = draw.textbbox((0, 0), label, font=font)
        tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
        draw.text((bx - tw / 2, by - th / 2 - bbox[1] * 0.5), label, fill=(255, 255, 255, 255), font=font)

    small_rgba = art.resize((target_size, target_size), Image.Resampling.LANCZOS)

    # Chuyển sang RGB: pixel mép bán trong suốt được hòa vào màu viền xám nên không lộ răng cưa
    out = Image.new("RGB", (target_size, target_size), TRANSPARENT_RGB)
    src_px = small_rgba.load()
    dst_px = out.load()
    bg_edge = OUTLINE_RGB

    for y in range(target_size):
        for x in range(target_size):
            r, g, b, a = src_px[x, y]
            if a < 110:
                dst_px[x, y] = TRANSPARENT_RGB
            else:
                alpha_f = a / 255.0
                cr = int(r * alpha_f + bg_edge[0] * (1.0 - alpha_f))
                cg = int(g * alpha_f + bg_edge[1] * (1.0 - alpha_f))
                cb = int(b * alpha_f + bg_edge[2] * (1.0 - alpha_f))
                if (cr, cg, cb) == TRANSPARENT_RGB:
                    cb = 5
                dst_px[x, y] = (cr, cg, cb)

    return out


def build_header_avatar(size: int = 36, bg_rgb: tuple[int, int, int] = (255, 255, 255)) -> Image.Image:
    """Avatar nhỏ trên thanh tiêu đề: chỉ mascot tròn + viền xám mảnh, không vòng màu."""
    hi = size * 4
    art = Image.new("RGBA", (hi, hi), (0, 0, 0, 0))
    ImageDraw.Draw(art).ellipse([0, 0, hi - 1, hi - 1], fill=OUTLINE_RGB + (255,))
    bw = max(2, hi // 40)
    m = _load_mascot_circle(hi - bw * 2)
    art.paste(m, (bw, bw), m)
    small = art.resize((size, size), Image.Resampling.LANCZOS)
    out = Image.new("RGB", (size, size), bg_rgb)
    out.paste(small, (0, 0), small)
    return out


def build_tray_image(size: int = 64) -> Image.Image:
    art = _load_mascot_circle(size * 4)
    return art.resize((size, size), Image.Resampling.LANCZOS)


def ensure_app_ico(force: bool = False) -> Path:
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)
    if not ICO_PATH.exists() or force:
        base = _load_mascot_circle(256)
        base.save(
            str(ICO_PATH),
            format="ICO",
            sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
        )
    return ICO_PATH
