#!/usr/bin/env python3
"""Build the revised Katun flyer (2 designs: 1 = white, 2 = turquoise no. 31) and the website images from the original flyer.

- Slot 1 (green in the original) is recolored to white, keeping the shirt shading and the printed logo.
- Slot 2 (blue in the original) is recolored to Katun colour no. 31 (SWATCH_31), keeping the shading and the logo.
- Slots 3-5 are dropped; the logo and the size chart are moved up.

Needs Pillow. Input : image/WhatsApp Image 2026-12-26 at 17.21.05.jpeg  (original flyer, not tracked in git)
Output: images/katun-flyer.jpg, images/katun-preview.jpg, images/katun-1.jpg, images/katun-2.jpg
"""
import colorsys
import os

from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "image", "WhatsApp Image 2026-12-26 at 17.21.05.jpeg")
OUT = os.path.join(ROOT, "images")

W, CANVAS_H = 1131, 1245
SLOT1 = (20, 250, 565, 565)  # x0, y0, x1, y1 of design 1 (green) in the original
SLOT2 = (575, 250, 1110, 565)  # design 2 (blue) in the original
# Katun colour no. 31 "Turquoise" from the colour chart (average of the swatch, sRGB)
SWATCH_31 = (0, 83, 132)


def clamp(v, lo=0.0, hi=1.0):
    return max(lo, min(hi, v))


def recolor_green_to_white(img, box):
    """Turn green shirt pixels inside `box` into white, keeping luminance as shading."""
    px = img.load()
    x0, y0, x1, y1 = box
    # reference brightness of the shirt, so folds stay darker than flat areas
    lums = []
    for y in range(y0, y1, 2):
        for x in range(x0, x1, 2):
            r, g, b = px[x, y]
            h, s, v = colorsys.rgb_to_hsv(r / 255, g / 255, b / 255)
            if 0.22 <= h <= 0.5 and s > 0.45:
                lums.append(0.299 * r + 0.587 * g + 0.114 * b)
    lums.sort()
    ref = lums[int(len(lums) * 0.95)]

    for y in range(y0, y1):
        for x in range(x0, x1):
            r, g, b = px[x, y]
            h, s, v = colorsys.rgb_to_hsv(r / 255, g / 255, b / 255)
            if not (0.18 <= h <= 0.55) or s < 0.015:
                continue
            lum = 0.299 * r + 0.587 * g + 0.114 * b
            # Start from a neutral grey of the original brightness (removes the green tint from the soft
            # edges and the drop shadow), then blend toward white shading as the pixel gets more green.
            w = clamp((s - 0.05) / 0.20)  # 0 for faint tints, 1 for saturated shirt green
            shade = clamp(lum / ref, 0.0, 1.0)
            white = 255 * (0.70 + 0.27 * shade)  # off-white so the shirt stays visible on the white flyer
            v_out = lum + (white - lum) * w
            px[x, y] = (round(v_out), round(v_out), round(v_out))


def recolor_blue_to_swatch(img, box, target):
    """Turn the blue shirt pixels inside `box` into the colour `target`, keeping the shading.

    Each pixel keeps its brightness relative to the flat part of the shirt, so folds and the printed logo stay.
    """
    px = img.load()
    x0, y0, x1, y1 = box
    lums = []
    for y in range(y0, y1, 2):
        for x in range(x0, x1, 2):
            r, g, b = px[x, y]
            h, s, v = colorsys.rgb_to_hsv(r / 255, g / 255, b / 255)
            if 0.5 <= h <= 0.62 and s > 0.45:
                lums.append(0.299 * r + 0.587 * g + 0.114 * b)
    lums.sort()
    ref = lums[int(len(lums) * 0.95)]  # brightness of the flat shirt colour

    tr, tg, tb = target
    for y in range(y0, y1):
        for x in range(x0, x1):
            r, g, b = px[x, y]
            h, s, v = colorsys.rgb_to_hsv(r / 255, g / 255, b / 255)
            if not (0.5 <= h <= 0.62) or s < 0.05:
                continue
            lum = 0.299 * r + 0.587 * g + 0.114 * b
            k = lum / ref                                  # shading: <1 in folds, >1 in highlights
            w = clamp((s - 0.05) / 0.20)                   # soft edge towards the original pixel
            nr, ng, nb = (min(255, round(c * k)) for c in (tr, tg, tb))
            px[x, y] = (round(r + (nr - r) * w), round(g + (ng - g) * w), round(b + (nb - b) * w))


def main():
    src = Image.open(SRC).convert("RGB")
    recolor_green_to_white(src, SLOT1)
    recolor_blue_to_swatch(src, SLOT2, SWATCH_31)

    flyer = Image.new("RGB", (W, CANVAS_H), (255, 255, 255))
    flyer.paste(src.crop((0, 0, W, 566)), (0, 0))                # header, note, designs 1 and 2
    logo = src.crop((595, 885, 1045, 1175))                      # big logo
    flyer.paste(logo, ((W - logo.width) // 2, 600))
    chart = src.crop((100, 1228, 1025, 1512))                    # size chart
    flyer.paste(chart, ((W - chart.width) // 2, 600 + logo.height + 35))

    os.makedirs(OUT, exist_ok=True)
    flyer.save(os.path.join(OUT, "katun-flyer.jpg"), quality=90)

    preview = flyer.crop((0, 90, W, CANVAS_H))
    preview.thumbnail((700, 700))
    preview.save(os.path.join(OUT, "katun-preview.jpg"), quality=80)

    # design thumbnails (front + back of one shirt colour with its number badge)
    flyer.crop((28, 256, 558, 562)).save(os.path.join(OUT, "katun-1.jpg"), quality=85)
    flyer.crop((562, 256, 1092, 562)).save(os.path.join(OUT, "katun-2.jpg"), quality=85)
    print("done:", flyer.size)


if __name__ == "__main__":
    main()
