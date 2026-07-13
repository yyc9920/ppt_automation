#!/usr/bin/env python3
"""Build 2026-06-21 worship PPT (예사모)."""
import copy, io, os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PIL import Image
import numpy as np

TEMPLATE = 'TEMPLATE.pptx'
SRC_DIR = 'ppt/2026-06-21'
OUT = 'result/2026-06-21_예사모.pptx'
BG_PATH = os.environ.get('BG_PATH', '')  # optional full-slide background image

SONGS = [
    # 1. 주 신실하심 놀라워 (주님의 은혜 넘치네) — 8 slides
    ('주 신실하심 놀라워_Wide.pptx', None, [
        ('주 신실하심 놀라워', '죄인의 마음 흔드네'),
        ('자비의 물가로 인도하시니', '그 무엇도 끊지 못해'),
        ('주여 기억하소서 주 백성 자녀들', '신실한 주님의 약속'),
        ('주님의 은혜 내게 넘치네', '나를 향한 주 은혜'),
        ('공의와 사랑 놀라워', '약한 자 들어 쓰시네'),
        ('구원의 노래로 인도하시니', '만백성 함께 찬양해'),
        ('주여 기억하소서 주 백성 자녀들', '신실한 주님의 약속'),
        ('주님의 은혜 내게 넘치네', '나를 향한 주 은혜'),
    ]),
    # 2. 더 원합니다 (예수 사랑합니다) — 6 slides
    ('더 원합니다 (예수 사랑합니다)_Wide.pptx', None, [
        ('예수 사랑합니다 사랑합니다', '온 마음 다하여'),
        ('오직 주님 한 분만', '간절히 더 원합니다'),
        ('예수 사랑합니다 사랑합니다', '온 마음 다하여'),
        ('오직 주님 한 분만', '간절히 더 원합니다'),
        ('넘쳐나네 넘쳐나네', '주를 향한 내 속에 갈망이'),
        ('주님께로 날 이끌어 주소서', '주님을 더 원합니다'),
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


def process_score(blob, pre_crop=None):
    """Strip background, keep score (notes/lyrics, dark OR colored text).

    Pixel-level alpha only (no row/col crop). Brightness-only (feedback 06-04):
      opaque     : min(R,G,B) < 165   (dark = notes/staff/black lyric)
      transparent: min(R,G,B) >= 205  (bright = paper/sky/white)
      mid        : alpha fade by brightness
    Saturation NOT used, so gold/colored lyrics & titles survive. Existing
    alpha (these scores are already RGBA w/ transparent paper) is preserved.
    """
    img = Image.open(io.BytesIO(blob))
    if pre_crop is not None:
        top_f, bot_f = pre_crop
        W, H = img.size
        img = img.crop((0, int(H * top_f), W, int(H * bot_f)))
    if img.mode == 'RGBA':
        arr = np.array(img)
    else:
        arr = np.array(img.convert('RGB'))
        alpha = np.full(arr.shape[:2] + (1,), 255, dtype=np.uint8)
        arr = np.concatenate([arr, alpha], axis=2)
    r, g, b, a = arr[..., 0], arr[..., 1], arr[..., 2], arr[..., 3]
    mn = np.minimum(np.minimum(r, g), b)

    LO, HI = 165, 205
    fade = ((HI - mn.astype(np.int16)).clip(0, HI - LO) * 255 // (HI - LO)).astype(np.uint8)
    new_a = np.where(mn < LO, 255, np.where(mn >= HI, 0, fade)).astype(np.uint8)
    arr[..., 3] = np.minimum(a, new_a)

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
    """Insert full-slide bg picture as the FIRST shape (behind everything)."""
    pic = slide.shapes.add_picture(io.BytesIO(bg_blob), 0, 0, width=SLIDE_W, height=SLIDE_H)
    sp = pic._element
    spTree = sp.getparent()
    spTree.remove(sp)
    spTree.insert(2, sp)


def add_picture_centered(slide, blob, pre_crop=None):
    blob, src_w, src_h = process_score(blob, pre_crop=pre_crop)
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
    for fn, pre_crop, lyrics in SONGS:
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
            add_picture_centered(slide, blob, pre_crop=pre_crop)
            total += 1
        print(f'{fn}: {len(imgs)} slides')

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
