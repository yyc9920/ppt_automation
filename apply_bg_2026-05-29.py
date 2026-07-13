#!/usr/bin/env python3
"""Apply background image behind every slide of the result PPTX."""
import io
from pptx import Presentation
from pptx.util import Emu

PPTX = 'result/2026-05-31_예사모.pptx'
BG = 'ppt/2026-05-29/bg.jpg'
SLIDE_W = 12192000
SLIDE_H = 6858000

prs = Presentation(PPTX)
with open(BG, 'rb') as f:
    data = f.read()

for slide in prs.slides:
    pic = slide.shapes.add_picture(io.BytesIO(data), 0, 0, width=Emu(SLIDE_W), height=Emu(SLIDE_H))
    spTree = pic._element.getparent()
    spTree.remove(pic._element)
    spTree.insert(2, pic._element)  # behind all other shapes

prs.save(PPTX)
print(f'bg applied to {len(prs.slides)} slides')
