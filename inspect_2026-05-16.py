#!/usr/bin/env python3
import os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

SRC = 'ppt/2026-05-16'
FILES = [
    '지금은엘리야때처럼_Wide.pptx',
    '주만의지해.pptx',
    '우리 주 하나님.pptx',
    '그크신하나님의사랑_Wide.pptx',
]

for fn in FILES:
    p = Presentation(os.path.join(SRC, fn))
    print(f'\n=== {fn} | {len(p.slides)} slides ===')
    for si, slide in enumerate(p.slides):
        has_pic = any(sh.shape_type == MSO_SHAPE_TYPE.PICTURE for sh in slide.shapes)
        texts = []
        for sh in slide.shapes:
            if sh.has_text_frame:
                t = sh.text_frame.text.strip()
                if t:
                    texts.append(t)
        print(f'  [{si}] pic={has_pic} | text={" | ".join(texts)[:200]}')
