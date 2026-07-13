#!/usr/bin/env python3
"""Build 2026-06-14 worship PPT."""
import copy, io, os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PIL import Image
import numpy as np

TEMPLATE = 'TEMPLATE.pptx'
SRC_DIR = 'ppt/2026-06-10'
OUT = 'result/2026-06-14_예사모.pptx'
BG_PATH = os.environ.get('BG_PATH', '')  # optional full-slide background image

SONGS = [
    # 1. 가서 제자삼으라 (12)
    ('가서 제자삼으라.pptx', None, [
        ('갈릴리 마을 그 숲속에서', '주님 그 열한 제자 다시 만나시사'),
        ('마지막 그들에게 말씀하시기를', '너희들은 가라 저 세상으로'),
        ('가서 제자 삼으라 세상 많은 사람들을', '세상 모든 영혼이 네게 달렸나니'),
        ('가서 제자 삼으라 나의 길을 가르치라', '내가 너희와 항상 함께 하리라'),
        ('지금도 우리 주 찾아오사', '어두워져 가는 저 세상 바라보며'),
        ('마지막 그들에게 부탁하시기를', '너희들은 가라 저 세상으로'),
        ('가서 제자 삼으라 세상 많은 사람들을', '세상 모든 영혼이 네게 달렸나니'),
        ('가서 제자 삼으라 나의 길을 가르치라', '내가 너희와 항상 함께 하리라'),
        ('미류나무 우거진 숲속에서', '주님 젊은 제자들 다시 부르시사'),
        ('마지막 그들에게 부탁하시기를', '너희들은 가라 저 캠퍼스로'),
        ('가서 제자 삼으라 세상 많은 사람들을', '세상 모든 영혼이 네게 달렸나니'),
        ('가서 제자 삼으라 나의 길을 가르치라', '내가 너희와 항상 함께 하리라'),
    ]),
    # 2. 전능하신 나의 주 하나님은 (능치 못하실 일 전혀 없네) (10)
    ('전능하신 나의주 하나님은.pptx', None, [
        ('전능하신 나의 주 하나님은', '능치 못하실 일 전혀 없네'),
        ('우리의 모든 간구도', '우리의 모든 생각도'),
        ('우리의 모든 꿈과', '모든 소망도'),
        ('신실하신 나의 주 하나님은', '우리의 모든 괴로움 바꿀 수 있네'),
        ('불가능한 일 행하시고', '죽은 자를 일으키시니'),
        ('그를 이길 자', '아무도 없네'),
        ('주의 말씀 의지하여', '깊은 곳에 그물 던져'),
        ('오늘 그가 놀라운 일을', '이루시는 것 보라'),
        ('주의 말씀 의지하여', '믿음으로 그물 던져'),
        ('믿는 자에겐', '능치 못함 없네'),
    ]),
    # 3. 비 준비하시니 (우리 주는 위대하며 / 시편 147편) (5)
    ('비 준비하시니(와이드).pptx', None, [
        ('우리 주는 위대하며 능력이 많으시도다', '그의 지혜 무궁하며 인자는 영원하도다'),
        ('상한 자를 고치시며 상처를 싸메시도다', '별들의 수를 세시며 이름을 붙이셨도다'),
        ('그가 구름으로 하늘을 덮으시며', '땅을 위하여 비 준비하시니'),
        ('예루살렘아 여호와를', '찬송할지어다 네 하나님을'),
        ('감사함으로 그 앞에 나가며', '주 임재 앞에 경배해'),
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
            # fallback: score is the slide background blipFill (e.g. 비 준비하시니 와이드)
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

    Pixel-level alpha only (no row/col crop):
      opaque   : min(R,G,B) < 165          (dark = notes/staff/outline/dark lyric)
      transparent: min(R,G,B) >= 205        (bright = sky/road/paper)
      mid      : alpha fade by brightness
    Saturation NOT used to strip, so gold/colored lyrics survive.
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
