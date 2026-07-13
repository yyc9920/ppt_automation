#!/usr/bin/env python3
import os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

p = Presentation('ppt/2026-05-16/주만의지해.pptx')
print('slides:', len(p.slides))
for si, slide in enumerate(p.slides):
    print(f'\n[{si}]')
    for sh in slide.shapes:
        print(f'  type={sh.shape_type} name={sh.name}')
        if sh.has_text_frame:
            for para in sh.text_frame.paragraphs:
                for run in para.runs:
                    print(f'    run: {run.text!r}')
