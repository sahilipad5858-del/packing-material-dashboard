#!/usr/bin/env python3
"""Turn the supplied Malpani Group logo photo/render into web assets:
  assets/logo.png        transparent, tightly cropped (header use)
  assets/icon-192.png    white tile + logo (favicon / Android home screen)
  assets/icon-512.png    white tile + logo

Usage: python tools/make_logo_icons.py [path-to-source.png]
Default source: ~/Downloads/Gemini_Generated_Image_24e7f929453fb3f3.png
"""
import sys
from pathlib import Path

import numpy as np
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
ASSETS = ROOT / "assets"
ASSETS.mkdir(exist_ok=True)

src = Path(sys.argv[1]) if len(sys.argv) > 1 else Path.home() / "Downloads" / "Gemini_Generated_Image_24e7f929453fb3f3.png"
img = Image.open(src).convert("RGB")
w, h = img.size
arr = np.asarray(img).astype(np.float32)

# background colour from corner patches
patch = 60
corners = np.concatenate([
    arr[:patch, :patch].reshape(-1, 3), arr[:patch, -patch:].reshape(-1, 3),
    arr[-patch:, :patch].reshape(-1, 3), arr[-patch:, -patch:].reshape(-1, 3),
])
bg = np.median(corners, axis=0)
dist = np.sqrt(((arr - bg) ** 2).sum(axis=2))
sat = arr.max(axis=2) - arr.min(axis=2)
mask = (dist > 55) | (sat > 70)
# ignore the generator watermark star in the bottom-right corner for the bounding box
mask[int(h * 0.90):, int(w * 0.90):] = False
# also blank it in the final image area
mask2 = mask.copy()
ys, xs = np.where(mask)
x0, x1, y0, y1 = xs.min(), xs.max(), ys.min(), ys.max()
pad = int(min(w, h) * 0.015)
x0, y0 = max(0, x0 - pad), max(0, y0 - pad)
x1, y1 = min(w - 1, x1 + pad), min(h - 1, y1 + pad)
print(f"source {w}x{h} bg={bg} logo bbox x{x0}-{x1} y{y0}-{y1}")

crop = arr[y0:y1 + 1, x0:x1 + 1]
dcrop = dist[y0:y1 + 1, x0:x1 + 1]
# blank watermark rectangle if it fell inside the crop (bottom-right corner of source)
gx0, gy0 = int(w * 0.90), int(h * 0.90)
if gx0 <= x1 and gy0 <= y1:
    dcrop[max(0, gy0 - y0):, max(0, gx0 - x0):] = 0

alpha_f = np.clip((dcrop - 28) * 2.4, 0, 255)
# de-spill: undo grey-background blending at semi-transparent edge pixels (orig ~= fg*a + bg*(1-a))
a = np.clip(alpha_f / 255.0, 0.15, 1.0)[..., None]
fg = np.clip((crop - (1 - a) * bg) / a, 0, 255)
rgba = np.dstack([fg.astype(np.uint8), alpha_f.astype(np.uint8)])
logo = Image.fromarray(rgba, "RGBA")
# web-sized master for the header
target_h = 720
if logo.height > target_h:
    logo = logo.resize((round(logo.width * target_h / logo.height), target_h), Image.LANCZOS)
logo.save(ASSETS / "logo.png", optimize=True)
print(f"assets/logo.png {logo.size}")

for size in (192, 512):
    canvas = Image.new("RGBA", (size, size), (255, 255, 255, 255))
    scale = min((size * 0.86) / logo.width, (size * 0.90) / logo.height)
    nw, nh = round(logo.width * scale), round(logo.height * scale)
    resized = logo.resize((nw, nh), Image.LANCZOS)
    canvas.alpha_composite(resized, ((size - nw) // 2, (size - nh) // 2))
    canvas.convert("RGB").save(ASSETS / f"icon-{size}.png", optimize=True)
    print(f"assets/icon-{size}.png ok")
