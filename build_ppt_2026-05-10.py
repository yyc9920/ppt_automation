#!/usr/bin/env python3
"""Build 2026-05-10 worship PPT."""
import copy, os
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.dml.color import RGBColor
from lxml import etree

TEMPLATE = 'TEMPLATE.pptx'
SRC_DIR = 'ppt/2026-05-06'
OUT = 'result/2026-05-10_예사모.pptx'

# (filename, [allowed slide indices or None for all])
SOURCES = [
    ('주 신실하심 놀라워_Wide.pptx', None),
    ('나는 믿네_Wide.pptx', None),
    ('하나님의 부르심_Wide.pptx', [4, 5, 6]),  # 후렴만
]

LYRICS = {
    # 주 신실하심 놀라워
    (0,0): ('주 신실하심 놀라워', '죄인의 마음 흔드네'),
    (0,1): ('자비의 물가로 인도하시니', '그 무엇도 끊지 못해'),
    (0,2): ('주여 기억하소서 주 백성 자녀들', '신실한 주님의 약속'),
    (0,3): ('주님의 은혜 내게 넘치네', '나를 향한 주 은혜'),
    (0,4): ('공의와 사랑 놀라워', '약한 자 들어 쓰시네'),
    (0,5): ('구원의 노래로 인도하시니', '만백성 함께 찬양해'),
    (0,6): ('주여 기억하소서 주 백성 자녀들', '신실한 주님의 약속'),
    (0,7): ('주님의 은혜 내게 넘치네', '나를 향한 주 은혜'),

    # 나는 믿네
    (1,0): ('내게 허락하신 시련을 통해', '나의 믿음 더욱 강하게 자라나고'),
    (1,1): ('험한 산과 골짜기 지나는 동안', '주께 더 가까이 나를 이끄시네'),
    (1,2): ('내가 겪는 시험이 어렵고 힘겨워도', '내 주님보다 크지 않네'),
    (1,3): ('내 앞에 바다가 갈라지지 않으면', '주가 나로 바다 위 걷게 하리'),
    (1,4): ('나는 믿네 주의 능력으로', '내 삶 새롭게 되리'),
    (1,5): ('나는 믿네 주의 능력으로', '담대히 나아가리라'),
    (1,6): ('주와 함께 싸워 승리하리라', '날마다 믿음으로 나 살아가리'),

    # 하나님의 부르심 (후렴)
    (2,4): ('날 부르신 뜻', '내 생각보다 크고'),
    (2,5): ('날 향한 계획', '나의 지혜로 측량 못하나'),
    (2,6): ('가장 좋은 길로 가장 완전한 길로', '오늘도 날 이끄심 믿네'),
}

# Layout constants (EMU)
SLIDE_W = 12192000
SLIDE_H = 6858000
TOPBAR_H = 1578318
PIC_AREA_TOP = TOPBAR_H + 100000
PIC_AREA_BOTTOM = SLIDE_H - 200000
PIC_AREA_H = PIC_AREA_BOTTOM - PIC_AREA_TOP
PIC_AREA_W = SLIDE_W - 400000
PIC_AREA_X = 200000


def extract_pictures():
    pics = []
    for fi, (fn, allowed) in enumerate(SOURCES):
        p = Presentation(os.path.join(SRC_DIR, fn))
        for si, slide in enumerate(p.slides):
            if allowed is not None and si not in allowed:
                continue
            for sh in slide.shapes:
                if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    img = sh.image
                    pics.append((fi, si, img.blob, img.ext, img.size[0], img.size[1]))
                    break
    return pics


def duplicate_slide(prs, src_slide):
    new_slide = prs.slides.add_slide(src_slide.slide_layout)
    for sh in list(new_slide.shapes):
        sp = sh._element
        sp.getparent().remove(sp)
    for sh in src_slide.shapes:
        new_el = copy.deepcopy(sh._element)
        new_slide.shapes._spTree.append(new_el)
    return new_slide


def _strip_bullet(p_el):
    nsmap = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
    pPr = p_el.find('a:pPr', nsmap)
    if pPr is None:
        pPr = etree.SubElement(p_el, '{http://schemas.openxmlformats.org/drawingml/2006/main}pPr')
        p_el.insert(0, pPr)
    for tag in ('buChar', 'buAutoNum', 'buBlip'):
        for el in pPr.findall(f'a:{tag}', nsmap):
            pPr.remove(el)
    if pPr.find('a:buNone', nsmap) is None:
        etree.SubElement(pPr, '{http://schemas.openxmlformats.org/drawingml/2006/main}buNone')


def _disable_autofit(tf_el):
    nsmap = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
    bodyPr = tf_el.find('a:bodyPr', nsmap)
    if bodyPr is not None:
        for tag in ('spAutoFit', 'normAutofit'):
            for el in bodyPr.findall(f'a:{tag}', nsmap):
                bodyPr.remove(el)


def set_lyric_text(slide, line1, line2):
    for sh in slide.shapes:
        if sh.has_text_frame and (sh.name == 'TextBox 6' or '[가사]' in sh.text_frame.text):
            tf = sh.text_frame
            sh.top = Emu(116418)
            sh.left = Emu(0)
            sh.width = Emu(12192000)
            sh.height = Emu(1200329)
            tf.clear()
            def _set_para(p, text):
                _strip_bullet(p._pPr.getparent() if hasattr(p, '_pPr') else p._p)
                run = p.add_run()
                run.text = text
                run.font.size = Pt(36)
                run.font.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                run.font.name = '나눔바른고딕 Light'
                p.alignment = 2
            p1 = tf.paragraphs[0]
            _set_para(p1, line1)
            if line2:
                p2 = tf.add_paragraph()
                _set_para(p2, line2)
            return


def autocrop_white(blob, ext):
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
    diff_thresh = diff.point(lambda p: 0 if p < 12 else 255)
    bbox = diff_thresh.getbbox()
    if bbox:
        pad = 8
        l, t, r, b = bbox
        l = max(0, l - pad); t = max(0, t - pad)
        r = min(img.size[0], r + pad); b = min(img.size[1], b + pad)
        img = img.crop((l, t, r, b))
    # Make near-white transparent
    rgba = img.convert('RGBA')
    px = rgba.load()
    w, h = rgba.size
    for y in range(h):
        for x in range(w):
            r, g, b, _ = px[x, y]
            mn = min(r, g, b)
            if mn >= 240:
                px[x, y] = (r, g, b, 0)
            elif mn >= 200:
                # soft edge fade
                px[x, y] = (r, g, b, int((240 - mn) * 255 / 40))
    out = io.BytesIO()
    rgba.save(out, format='PNG')
    return out.getvalue(), rgba.size[0], rgba.size[1]


def add_picture_centered(slide, blob, ext, src_w, src_h, autocrop=False):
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


REMOVE_NAMES = {'그림 8', 'AutoShape 13', 'AutoShape 14', 'AutoShape 15', 'AutoShape 16'}

def remove_template_picture_placeholder(slide):
    for sh in list(slide.shapes):
        if sh.name in REMOVE_NAMES or (sh.has_text_frame and '[악보]' in sh.text_frame.text):
            sp = sh._element
            sp.getparent().remove(sp)


def main():
    prs = Presentation(TEMPLATE)
    template_slide = prs.slides[0]
    initial_count = len(prs.slides._sldIdLst)
    pics = extract_pictures()
    print(f'extracted {len(pics)} pictures')

    new_slides = []
    for fi, si, blob, ext, w, h in pics:
        line1, line2 = LYRICS[(fi, si)]
        slide = duplicate_slide(prs, template_slide)
        set_lyric_text(slide, line1, line2)
        remove_template_picture_placeholder(slide)
        add_picture_centered(slide, blob, ext, w, h, autocrop=True)
        new_slides.append(slide)

    sldIdLst = prs.slides._sldIdLst
    for _ in range(initial_count):
        rId = sldIdLst[0].rId
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldIdLst[0])

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    prs.save(OUT)
    print(f'saved {OUT} ({len(new_slides)} slides)')


if __name__ == '__main__':
    main()
