#!/usr/bin/env python3
"""Build 2026-07-05 worship PPT (예사모).

Songs (both cwy0675 NWC Wide, WHITE bg, burned-in mini title):
  1. 주님같은 반석은 없도다        — 5 slides
  2. 나의 영혼이 (오직 주만이)      — 16 slides  (시편 62편, 이유정/송정미)

Score transparency: brightness rule (opaque min(RGB)<165, transparent >=205,
alpha fade between). Pixel-level alpha only, final crop by alpha bbox — no
row/col masking. Set BG_PATH env to apply a full-slide background image.
"""
import copy, io, os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from PIL import Image
import numpy as np
from scipy import ndimage

MINI_TITLE_RGB = RGBColor(0x8B, 0x2E, 0x16)  # maroon (only used if mini_title set)

TEMPLATE = 'TEMPLATE.pptx'
SRC_DIR = 'ppt/2026-07-04'
OUT = 'result/2026-07-05_예사모.pptx'
BG_PATH = os.environ.get('BG_PATH', '')  # optional full-slide background image

SONGS = [
    # (file, bg_mode, mini_title, [(line1, line2), ...])
    ('주님같은 반석은 없도다.pptx', 'white', None, [
        ('주님 같은 반석은 없도다', '찬양받기 합당하신 이름'),
        ('변치 않으시는', '구원의 반석'),
        ('신실하시고 진실하신 주', '주님 같은 반석은 없도다'),
        ('만세 반석 예수 내 반석', '만세 반석 예수 내 반석'),
        ('만세 반석 예수 내 반석', '주님 같은 반석은 없도다'),
    ]),
    ('나의 영혼이 (오직 주만이).pptx', 'white', None, [
        ('나의 영혼이 잠잠히', '하나님만 바람이여'),
        ('나의 구원이 그에게서', '나는도다'),
        ('나의 영혼아 잠잠히', '하나님만 바라라'),
        ('나의 소망이 저에게서', '나는도다'),
        ('오직 주만이 나의 반석', '나의 구원이시니'),
        ('오직 주만이 나의 산성', '내가 요동치 아니하리'),
        ('나의 영혼이 간절히', '여호와를 갈망하며'),
        ('나의 입술이 여호와를', '찬양하리'),
        ('나의 영혼이 즐거이', '여호와를 따르리니'),
        ('나의 평생에 여호와를', '송축하리'),
        ('오직 주만이 나의 반석', '나의 구원이시니'),
        ('오직 주만이 나의 산성', '내가 요동치 아니하리'),
        ('나의 구원 나의 영광', '하나님께 있으니'),
        ('내 힘의 반석과', '피난처 되시네'),
        ('오직 주만이 나의 반석', '나의 구원이시니'),
        ('오직 주만이 나의 산성', '내가 요동치 아니하리'),
    ]),
]

SLIDE_W = 12192000
SLIDE_H = 6858000
TOPBAR_H = 1316747
PIC_AREA_TOP = TOPBAR_H
PIC_AREA_BOTTOM = SLIDE_H
PIC_AREA_H = PIC_AREA_BOTTOM - PIC_AREA_TOP
PIC_AREA_W = SLIDE_W
PIC_AREA_X = 0

NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'


def extract_pic_images(path):
    out = []
    p = Presentation(path)
    for slide in p.slides:
        blob = None
        best = 0
        for sh in slide.shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                area = (sh.width or 0) * (sh.height or 0)
                if area >= best:
                    best = area
                    blob = sh.image.blob
        if blob is None:
            blip = slide._element.find('.//p:cSld/p:bg//a:blip', {
                'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
                'a': NS_A})
            if blip is not None:
                rid = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                if rid:
                    blob = slide.part.related_part(rid).blob
        out.append(blob)
    return out


def _alpha_brightness(arr, region=None):
    """alpha from brightness: opaque mn<LO, transparent mn>=HI, fade between."""
    r, g, b, a = arr[..., 0], arr[..., 1], arr[..., 2], arr[..., 3]
    mn = np.minimum(np.minimum(r, g), b)
    LO, HI = 165, 205
    fade = ((HI - mn.astype(np.int16)).clip(0, HI - LO) * 255 // (HI - LO)).astype(np.uint8)
    new_a = np.where(mn < LO, 255, np.where(mn >= HI, 0, fade)).astype(np.uint8)
    if region is not None:
        new_a = np.where(region, new_a, 0).astype(np.uint8)
    return np.minimum(a, new_a)


def process_score(blob, bg_mode='white'):
    """Strip background, keep score (notes/staff/lyrics). Pixel-level alpha only."""
    img = Image.open(io.BytesIO(blob))
    if img.mode == 'RGBA':
        arr = np.array(img)
    else:
        arr = np.array(img.convert('RGB'))
        alpha = np.full(arr.shape[:2] + (1,), 255, dtype=np.uint8)
        arr = np.concatenate([arr, alpha], axis=2)

    if bg_mode == 'black':
        r, g, b = arr[..., 0], arr[..., 1], arr[..., 2]
        mn = np.minimum(np.minimum(r, g), b)
        paper = mn >= 200
        region = ndimage.binary_dilation(paper, iterations=12)
        arr[..., 3] = _alpha_brightness(arr, region=region)
    else:
        arr[..., 3] = _alpha_brightness(arr)

    img2 = Image.fromarray(arr, 'RGBA')
    bbox = img2.getbbox()
    if bbox:
        pad = 4
        l, t, r2, b2 = bbox
        l = max(0, l - pad); t = max(0, t - pad)
        r2 = min(img2.size[0], r2 + pad); b2 = min(img2.size[1], b2 + pad)
        img2 = img2.crop((l, t, r2, b2))
    out = io.BytesIO()
    img2.save(out, format='PNG')
    return out.getvalue(), img2.size[0], img2.size[1]


def duplicate_slide(prs, src_slide):
    new_slide = prs.slides.add_slide(src_slide.slide_layout)
    for sh in list(new_slide.shapes):
        sp = sh._element
        sp.getparent().remove(sp)
    for sh in src_slide.shapes:
        new_el = copy.deepcopy(sh._element)
        new_slide.shapes._spTree.append(new_el)
    return new_slide


_TEMPLATE_TEXTBOX6 = None


def _get_template_textbox6():
    global _TEMPLATE_TEXTBOX6
    if _TEMPLATE_TEXTBOX6 is None:
        tpl = Presentation(TEMPLATE)
        for s in tpl.slides:
            for sh in s.shapes:
                if sh.name == 'TextBox 6':
                    _TEMPLATE_TEXTBOX6 = sh._element
                    return _TEMPLATE_TEXTBOX6
            break
    return _TEMPLATE_TEXTBOX6


def set_lyric_text(slide, line1, line2):
    nsmap = {'a': NS_A}
    for sh in list(slide.shapes):
        if sh.has_text_frame and sh.name == 'TextBox 6':
            old = sh._element
            parent = old.getparent()
            new = copy.deepcopy(_get_template_textbox6())
            parent.replace(old, new)
            paras = new.findall('.//a:p', nsmap)
            lines = [line1, line2 if line2 else '']
            for i, para in enumerate(paras[:2]):
                runs = para.findall('a:r', nsmap)
                if not runs:
                    continue
                t = runs[0].find('a:t', nsmap)
                t.text = lines[i] if i < len(lines) else ''
                for r in runs[1:]:
                    para.remove(r)
            return


REMOVE_NAMES = {'그림 8', 'AutoShape 13', 'AutoShape 14', 'AutoShape 15', 'AutoShape 16', 'Picture 3'}


def remove_template_score_placeholder(slide):
    for sh in list(slide.shapes):
        if sh.name in REMOVE_NAMES or (sh.has_text_frame and '[악보]' in sh.text_frame.text):
            sp = sh._element
            sp.getparent().remove(sp)


def add_background(slide, bg_blob):
    pic = slide.shapes.add_picture(io.BytesIO(bg_blob), 0, 0, width=SLIDE_W, height=SLIDE_H)
    sp = pic._element
    spTree = sp.getparent()
    spTree.remove(sp)
    spTree.insert(2, sp)


def add_mini_title(slide, text):
    x = Emu(228600)
    y = Emu(PIC_AREA_TOP + 60000)
    w = Emu(6000000)
    h = Emu(640000)
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = '♬ ' + text
    f = r.font
    f.bold = True
    f.size = Pt(26)
    f.color.rgb = MINI_TITLE_RGB
    f.name = '맑은 고딕'
    return tb


def add_picture_centered(slide, blob, bg_mode='white'):
    blob, src_w, src_h = process_score(blob, bg_mode=bg_mode)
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
    slide.shapes.add_picture(io.BytesIO(blob), x, y, width=w, height=h)


def main():
    bg_blob = None
    if BG_PATH and os.path.exists(BG_PATH):
        with open(BG_PATH, 'rb') as f:
            bg_blob = f.read()
        print(f'bg: {BG_PATH}')

    prs = Presentation(TEMPLATE)
    template_slide = None
    for s in prs.slides:
        template_slide = s
        break
    initial = len(prs.slides._sldIdLst)
    total = 0
    for fn, bg_mode, mini_title, lyrics in SONGS:
        path = os.path.join(SRC_DIR, fn)
        imgs = extract_pic_images(path)
        assert len(imgs) == len(lyrics), f'{fn}: {len(imgs)} imgs vs {len(lyrics)} lyrics'
        for blob, (l1, l2) in zip(imgs, lyrics):
            if blob is None:
                continue
            slide = duplicate_slide(prs, template_slide)
            remove_template_score_placeholder(slide)
            if bg_blob is not None:
                add_background(slide, bg_blob)
            set_lyric_text(slide, l1, l2)
            add_picture_centered(slide, blob, bg_mode=bg_mode)
            if mini_title:
                add_mini_title(slide, mini_title)
            total += 1
        print(f'{fn}: {len(imgs)} slides ({bg_mode} bg)')

    sldIdLst = prs.slides._sldIdLst
    for _ in range(initial):
        rId = sldIdLst[0].rId
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldIdLst[0])

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    prs.save(OUT)
    print(f'saved {OUT} ({total} slides)')


if __name__ == '__main__':
    main()
