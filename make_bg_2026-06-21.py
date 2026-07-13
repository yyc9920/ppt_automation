#!/usr/bin/env python3
"""Generate a clean, uniformly-bright blue sky gradient background.

Per feedback 2026-06-04: uniform bright blue sky, NO dark terrain elements,
so black notes/lyrics keep strong contrast everywhere. Lightest at the bottom
(where lyrics sit) for max readability.
"""
import numpy as np
from PIL import Image

W, H = 1920, 1080
# top -> bottom. Both bright (min channel >= 150) so dark notes pop.
TOP = np.array([150, 196, 236], dtype=np.float64)   # soft sky blue
BOT = np.array([234, 245, 255], dtype=np.float64)    # near-white pale blue

t = np.linspace(0, 1, H)[:, None]            # 0 at top .. 1 at bottom
# ease so most of the frame stays light; deeper blue only near very top
t = t ** 0.85
row = TOP[None, :] * (1 - t) + BOT[None, :] * t      # (H,3)
arr = np.repeat(row[:, None, :], W, axis=1).astype(np.uint8)

Image.fromarray(arr, 'RGB').save('.work/bg_sky.png')
print('saved .work/bg_sky.png', (W, H), 'min', arr.min(), 'max', arr.max())
