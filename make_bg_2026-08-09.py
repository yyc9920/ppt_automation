#!/usr/bin/env python3
"""Generate the 2026-08-09 slide background.

Per the feedback log (2026-06-04 / 2026-07-04) the user prefers a uniformly
bright blue sky gradient — no dark terrain, no busy close-ups — so black notes
and lyrics stay readable everywhere on the slide. Generated programmatically so
it needs no network access.

Output: .work/bg_2026-08-09_sky.jpg (1920x1080, JPEG q85)
"""
import os
import numpy as np
from PIL import Image, ImageFilter

W, H = 1920, 1080
OUT = '.work/bg_2026-08-09_sky.jpg'

# top -> bottom: deeper (but still light) sky blue fading to near-white horizon
TOP = np.array([116, 178, 232], dtype=np.float64)
BOT = np.array([238, 248, 255], dtype=np.float64)


def gradient():
    t = np.linspace(0.0, 1.0, H)[:, None]
    t = t ** 0.85  # keep the lower half generously bright
    col = TOP[None, :] * (1 - t) + BOT[None, :] * t
    return np.repeat(col[:, None, :], W, axis=1)


def soft_clouds(seed=20260809):
    """Very low-contrast white haze so the sky is not a flat wash."""
    rng = np.random.default_rng(seed)
    acc = np.zeros((H, W), dtype=np.float64)
    for octave, weight in ((8, 0.55), (16, 0.28), (32, 0.17)):
        small = rng.random((octave, int(octave * W / H) + 1))
        img = Image.fromarray((small * 255).astype(np.uint8)).resize((W, H), Image.BICUBIC)
        acc += weight * (np.asarray(img, dtype=np.float64) / 255.0)
    acc = (acc - acc.min()) / (acc.max() - acc.min())
    acc = np.clip((acc - 0.45) / 0.55, 0, 1) ** 1.6  # only the brightest wisps
    haze = Image.fromarray((acc * 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(28))
    return np.asarray(haze, dtype=np.float64) / 255.0


def main():
    base = gradient()
    mask = soft_clouds()[:, :, None]
    # blend toward white; capped low so nothing gets busy behind the score
    out = base * (1 - 0.45 * mask) + np.array([255.0, 255.0, 255.0]) * (0.45 * mask)
    img = Image.fromarray(np.clip(out, 0, 255).astype(np.uint8), 'RGB')
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    img.save(OUT, format='JPEG', quality=85)
    arr = np.asarray(img, dtype=np.float64)
    lum = 0.299 * arr[..., 0] + 0.587 * arr[..., 1] + 0.114 * arr[..., 2]
    print(f'saved {OUT} {img.size} {os.path.getsize(OUT)/1024:.0f}KB')
    print(f'luminance min={lum.min():.0f} mean={lum.mean():.0f} max={lum.max():.0f}')


if __name__ == '__main__':
    main()
