# -*- coding: utf-8 -*-
"""生成 PPT 背景、封面裁切图与二维码。"""
import os
import urllib.request

from PIL import Image, ImageDraw, ImageFilter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ASSETS = os.path.join(ROOT, "assets")
SHOTS = os.path.join(ROOT, "截图")
os.makedirs(ASSETS, exist_ok=True)

W, H = 1920, 1080


def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def vertical_gradient(top, bottom):
    img = Image.new("RGB", (W, H))
    d = ImageDraw.Draw(img)
    for y in range(H):
        d.line([(0, y), (W, y)], fill=lerp(top, bottom, y / (H - 1)))
    return img


def add_glow(img, cx, cy, r, color, alpha):
    layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=color + (alpha,))
    layer = layer.filter(ImageFilter.GaussianBlur(r // 3))
    img.alpha_composite(layer)
    return img


def add_grid(img, color, alpha, step=64):
    layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    for x in range(0, W, step):
        d.line([(x, 0), (x, H)], fill=color + (alpha,), width=1)
    for y in range(0, H, step):
        d.line([(0, y), (W, y)], fill=color + (alpha,), width=1)
    img.alpha_composite(layer)
    return img


# ---------------------------------------------------------------- 浅色背景
light = vertical_gradient((255, 255, 255), (240, 245, 253)).convert("RGBA")
light = add_glow(light, int(W * 0.86), int(H * 0.10), 620, (31, 94, 255), 26)
light = add_glow(light, int(W * 0.06), int(H * 0.94), 560, (255, 122, 89), 18)
light = add_glow(light, int(W * 0.45), int(H * 0.55), 700, (15, 159, 159), 10)
light = add_grid(light, (120, 150, 200), 16)
light.convert("RGB").save(os.path.join(ASSETS, "bg-light.png"), quality=95)

# ---------------------------------------------------------------- 深色背景
dark = vertical_gradient((9, 16, 30), (16, 32, 56)).convert("RGBA")
dark = add_glow(dark, int(W * 0.80), int(H * 0.06), 780, (31, 94, 255), 60)
dark = add_glow(dark, int(W * 0.02), int(H * 1.02), 640, (15, 159, 159), 34)
dark = add_glow(dark, int(W * 0.52), int(H * 0.62), 520, (200, 241, 105), 12)
dark = add_grid(dark, (120, 170, 255), 12)
dark.convert("RGB").save(os.path.join(ASSETS, "bg-dark.png"), quality=95)

# ---------------------------------------------------------------- 封面裁切
src = Image.open(os.path.join(SHOTS, "desktop-01-home.png"))
w, h = src.size
# 去掉大面积留白，只保留卡片主体（比例约 1.46）
box = (int(w * 0.132), int(h * 0.105), int(w * 0.868), int(h * 0.898))
card = src.crop(box)
card.save(os.path.join(ASSETS, "cover-card.png"))

# 通关画面裁切（用于“结果”页）
win = Image.open(os.path.join(SHOTS, "desktop-05-win.png"))
w2, h2 = win.size
win.crop((int(w2 * 0.132), int(h2 * 0.09), int(w2 * 0.868), int(h2 * 0.90))).save(
    os.path.join(ASSETS, "win-card.png"))

# ---------------------------------------------------------------- 手机截图裁切
for name, out in (("mobile-01-home.png", "phone-home.png"), ("mobile-02-playing.png", "phone-play.png")):
    im = Image.open(os.path.join(SHOTS, name))
    pw, ph = im.size
    im.crop((int(pw * 0.32), int(ph * 0.098), int(pw * 0.68), int(ph * 0.902))).save(
        os.path.join(ASSETS, out))

# ---------------------------------------------------------------- 二维码
URL = "https://a462dcdf42b570.app.lhr.life"
qr_path = os.path.join(ASSETS, "qr.png")
try:
    api = "https://api.qrserver.com/v1/create-qr-code/?size=600x600&margin=0&data=" + urllib.parse.quote(URL, safe="")
    urllib.request.urlretrieve(api, qr_path)
    print("qr ok", os.path.getsize(qr_path))
except Exception as exc:  # noqa: BLE001
    print("qr failed:", exc)

print("assets:", sorted(os.listdir(ASSETS)))
