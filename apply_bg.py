#!/usr/bin/env python3
"""Apply background image to each slide of result PPTX."""
import io
from pptx import Presentation
from pptx.util import Emu

PPTX = 'result/2026-05-10_예사모.pptx'
BG = 'ppt/2026-05-06/bg.jpg'
SLIDE_W = 12192000
SLIDE_H = 6858000

prs = Presentation(PPTX)
with open(BG, 'rb') as f:
    data = f.read()

for slide in prs.slides:
    pic = slide.shapes.add_picture(io.BytesIO(data), 0, 0, width=Emu(SLIDE_W), height=Emu(SLIDE_H))
    spTree = pic._element.getparent()
    spTree.remove(pic._element)
    # insert after non-shape elements (nvGrpSpPr, grpSpPr) at index 2
    spTree.insert(2, pic._element)

prs.save(PPTX)
print(f'bg applied to {len(prs.slides)} slides')
