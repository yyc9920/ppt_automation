#!/usr/bin/env python3
"""Build weekly worship PPT from TEMPLATE + per-slide source images + lyrics."""
import copy, os, re, zipfile
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.dml.color import RGBColor
from lxml import etree

TEMPLATE = 'TEMPLATE.pptx'
SRC_DIR = 'ppt/2026-05-03'
OUT = 'result/2026-05-03_예사모.pptx'

ORDER = [
    '주님같은 반석은 없도다.pptx',
    '주님을 보게 하소서.pptx',
    '주의 아름다움을 말로 다.pptx',
    '나는 찬양하리라.pptx',
]

# (file_idx, slide_idx) -> (line1, line2)
LYRICS = {
    (0,0): ('주님 같은 반석은 없도다', '찬양받기 합당하신 이름'),
    (0,1): ('변치 않으시는', '구원의 반석'),
    (0,2): ('신실하시고 진실하신 주', '주님 같은 반석은 없도다'),
    (0,3): ('만세 반석 예수 내 반석', '만세 반석 예수 내 반석'),
    (0,4): ('만세 반석 예수 내 반석', '주님 같은 반석은 없도다'),

    (1,0): ('나의 주님께 찬양드리며', '그 크신 사랑 주 임재 감사해'),
    (1,1): ('어두움 속에 찾아오셔서', '주님의 영광 보게 하시네'),
    (1,2): ('의심하는 나를', '손 내밀어 잡아주시네'),
    (1,3): ('두려운 맘 내려놓고', '주 바라봅니다'),
    (1,4): ('주님을 보게 하소서', '나를 붙드소서'),
    (1,5): ('내 뜻과 내 생각 내려놓고', ''),
    (1,6): ('주님 앞에 나 엎드려', '주의 음성 기다리니'),
    (1,7): ('나를 부르실 때', '믿음으로 걸어가리'),

    (2,0): ('주의 아름다움을 말로 다', '형언할 수 없고'),
    (2,1): ('주님의 그 놀라우심은', '다 표현할 수가 없네'),
    (2,2): ('누가 그 지혜를 깨닫고', '누가 깊은 사랑 측량할까'),
    (2,3): ('보좌에 앉으신 주의 위엄', '아름다우신 주님'),
    (2,4): ('내가 주를 경외하므로', '주님 앞에 홀로 섭니다'),
    (2,5): ('찬양 받으시기 합당한', '거룩하신 주님'),

    (3,0): ('나는 찬양하리라 주님', '그 이름 찬양 예수'),
    (3,1): ('크신 주 이름 나 찬양하리라', '나는 찬양하리라 주님'),
    (3,2): ('그 이름 찬양 예수 크신 주 이름', '나 찬양하리라'),
    (3,3): ('나는 영광 돌리리 주께', '영광의 이름 예수'),
    (3,4): ('크신 주 이름 나 찬양하리라', '나는 영광 돌리리 주께'),
    (3,5): ('영광의 이름 예수 크신 주 이름', '나 찬양하리라'),
}

# Layout constants (EMU)
SLIDE_W = 12192000
SLIDE_H = 6858000
TOPBAR_H = 1578318  # bottom of lyric area (top bar + textbox)
PIC_AREA_TOP = TOPBAR_H + 100000
PIC_AREA_BOTTOM = SLIDE_H - 200000
PIC_AREA_H = PIC_AREA_BOTTOM - PIC_AREA_TOP
PIC_AREA_W = SLIDE_W - 400000
PIC_AREA_X = 200000


def extract_pictures():
    """Returns list of (file_idx, slide_idx, blob, ext, w_px, h_px)."""
    pics = []
    for fi, fn in enumerate(ORDER):
        p = Presentation(os.path.join(SRC_DIR, fn))
        for si, slide in enumerate(p.slides):
            for sh in slide.shapes:
                if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    img = sh.image
                    pics.append((fi, si, img.blob, img.ext, img.size[0], img.size[1]))
                    break
    return pics


def duplicate_slide(prs, src_slide):
    """Duplicate src_slide and return new slide. Adds blank layout copy."""
    blank = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    new_slide = prs.slides.add_slide(src_slide.slide_layout)
    # Remove default placeholders
    for sh in list(new_slide.shapes):
        sp = sh._element
        sp.getparent().remove(sp)
    # Copy each shape from source
    for sh in src_slide.shapes:
        new_el = copy.deepcopy(sh._element)
        new_slide.shapes._spTree.append(new_el)
    return new_slide


def _strip_bullet(p_el):
    """Add buNone to paragraph properties to suppress inherited bullet."""
    nsmap = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
    pPr = p_el.find('a:pPr', nsmap)
    if pPr is None:
        pPr = etree.SubElement(p_el, '{http://schemas.openxmlformats.org/drawingml/2006/main}pPr')
        p_el.insert(0, pPr)
    # remove existing bullet children
    for tag in ('buChar', 'buAutoNum', 'buBlip'):
        for el in pPr.findall(f'a:{tag}', nsmap):
            pPr.remove(el)
    if pPr.find('a:buNone', nsmap) is None:
        etree.SubElement(pPr, '{http://schemas.openxmlformats.org/drawingml/2006/main}buNone')


def _disable_autofit(tf_el):
    """Set bodyPr to no auto-size so explicit height is honored."""
    nsmap = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
    bodyPr = tf_el.find('a:bodyPr', nsmap)
    if bodyPr is not None:
        for tag in ('spAutoFit', 'normAutofit'):
            for el in bodyPr.findall(f'a:{tag}', nsmap):
                bodyPr.remove(el)


def set_lyric_text(slide, line1, line2):
    """Find TextBox 6 (lyric placeholder) and set 2 lines."""
    for sh in slide.shapes:
        if sh.has_text_frame and '[가사]' in sh.text_frame.text:
            tf = sh.text_frame
            _disable_autofit(tf._txBody)
            sh.height = Emu(1500000)
            tf.clear()
            def _set_para(p, text):
                _strip_bullet(p._pPr.getparent() if hasattr(p, '_pPr') else p._p)
                run = p.add_run()
                run.text = text
                run.font.size = Pt(36)
                run.font.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                p.alignment = 2  # center
            p1 = tf.paragraphs[0]
            _set_para(p1, line1)
            if line2:
                p2 = tf.add_paragraph()
                _set_para(p2, line2)
            return


def autocrop_white(blob, ext):
    """Trim near-white border from image. Returns (new_blob, new_w, new_h)."""
    import io
    from PIL import Image, ImageChops
    img = Image.open(io.BytesIO(blob))
    if img.mode in ('RGBA','LA') or (img.mode == 'P' and 'transparency' in img.info):
        bg_img = Image.new('RGB', img.size, (255,255,255))
        bg_img.paste(img.convert('RGBA'), mask=img.convert('RGBA').split()[-1])
        img = bg_img
    else:
        img = img.convert('RGB')
    bg = Image.new('RGB', img.size, (255,255,255))
    diff = ImageChops.difference(img, bg)
    # threshold: ignore <=10 noise
    diff = diff.point(lambda p: 0 if p < 12 else 255)
    bbox = diff.getbbox()
    if not bbox:
        return blob, img.size[0], img.size[1]
    # add small padding
    pad = 8
    l, t, r, b = bbox
    l = max(0, l - pad); t = max(0, t - pad)
    r = min(img.size[0], r + pad); b = min(img.size[1], b + pad)
    cropped = img.crop((l, t, r, b))
    out = io.BytesIO()
    cropped.save(out, format='PNG')
    return out.getvalue(), cropped.size[0], cropped.size[1]


def add_picture_centered(slide, blob, ext, src_w, src_h, autocrop=False):
    """Add picture into PIC_AREA, preserve aspect, center. Optionally auto-crop white border."""
    import io
    if autocrop:
        blob, src_w, src_h = autocrop_white(blob, ext)
    src_ratio = src_w / src_h
    area_ratio = PIC_AREA_W / PIC_AREA_H
    if src_ratio > area_ratio:
        w = PIC_AREA_W
        h = int(w / src_ratio)
    else:
        h = PIC_AREA_H
        w = int(h * src_ratio)
    x = PIC_AREA_X + (PIC_AREA_W - w) // 2
    y = PIC_AREA_TOP + (PIC_AREA_H - h) // 2
    img_stream = io.BytesIO(blob)
    slide.shapes.add_picture(img_stream, x, y, width=w, height=h)


def remove_template_picture_placeholder(slide):
    """Remove the [악보] placeholder TextBox 3."""
    for sh in list(slide.shapes):
        if sh.has_text_frame and '[악보]' in sh.text_frame.text:
            sp = sh._element
            sp.getparent().remove(sp)
            return


def main():
    prs = Presentation(TEMPLATE)
    template_slide = prs.slides[0]
    pics = extract_pictures()
    print(f'extracted {len(pics)} pictures')

    # Build new slides; we will keep template slide as slide 1 modified, then add the rest
    # Better: duplicate template for each, then delete original template at end
    new_slides = []
    for fi, si, blob, ext, w, h in pics:
        line1, line2 = LYRICS[(fi, si)]
        slide = duplicate_slide(prs, template_slide)
        set_lyric_text(slide, line1, line2)
        remove_template_picture_placeholder(slide)
        add_picture_centered(slide, blob, ext, w, h, autocrop=(fi == 1))
        new_slides.append(slide)

    # Remove original template slide (slide 0)
    sldIdLst = prs.slides._sldIdLst
    rId = sldIdLst[0].rId
    prs.part.drop_rel(rId)
    sldIdLst.remove(sldIdLst[0])

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    prs.save(OUT)
    print(f'saved {OUT} ({len(new_slides)} slides)')


if __name__ == '__main__':
    main()
