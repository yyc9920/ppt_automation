#!/usr/bin/env python3
"""Build 2026-05-29 worship PPT."""
import copy, io, os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PIL import Image
import numpy as np

TEMPLATE = 'TEMPLATE.pptx'
SRC_DIR = 'ppt/2026-05-29'
OUT = 'result/2026-05-31_예사모.pptx'

SONGS = [
    # 1. 지금은 엘리야 때처럼 (12)
    ('지금은 엘리야 때처럼_Wide.pptx', None, [
        ('지금은 엘리야 때처럼', '주 말씀이 선포되고'),
        ('또 주의 종 모세의 때와 같이', '언약이 성취되네'),
        ('비록 전쟁과 기근과 핍박', '환난 날이 다가와도'),
        ('우리는 광야에 외치는 소리', '주의 길을 예비하라'),
        ('보라 주님 구름 타시고', '나팔 불 때에 다시 오시네'),
        ('모두 외치세 이는 은혜의 해니', '시온에서 구원이 임하네'),
        ('또 에스겔의 환상처럼', '마른 뼈가 살아나며'),
        ('또 주의 종 다윗의 때와 같이', '예배가 회복되네'),
        ('추수할 때가 이르러', '들판은 희어졌네'),
        ('우리는 추수할 일꾼 되어', '주 말씀을 선포하리'),
        ('보라 주님 구름 타시고', '나팔 불 때에 다시 오시네'),
        ('모두 외치세 이는 은혜의 해니', '시온에서 구원이 임하네'),
    ]),
    # 2. 아무것도 두려워 말라 (7)
    ('아무것도 두려워 말라_Wide.pptx', None, [
        ('아무것도 두려워 말라', '주 나의 하나님이 지켜주시네'),
        ('놀라지 마라 겁내지 마라', '주님 나를 지켜주시네'),
        ('아무것도 두려워 말라', '주 나의 하나님이 지켜주시네'),
        ('놀라지 마라 겁내지 마라', '주님 나를 지켜주시네'),
        ('내 맘이 힘에 겨워 지칠지라도', '주님 나의 힘이 되시네'),
        ('세상의 험한 풍파 몰아칠 때도', '주님 나를 지켜주시네'),
        ('주님은 나의 산성 주님은 나의 요새', '주님은 나의 소망 나의 힘이 되신 여호와'),
    ]),
    # 3. 하나님이시여 (마커스) (6)
    ('하나님이시여_Wide.pptx', None, [
        ('하나님이시여 하나님이시여', '주는 나의 하나님이시로다'),
        ('나의 몸과 마음 주를 갈망하며', '이제 내가 주께 고백하는 말'),
        ('여호와는 나의 빛이요', '여호와는 나의 구원이시니'),
        ('내가 누구를 두려워하리요', '여호와는 생명의 피난처시니'),
        ('주의 인자가 생명보다 나으므로', '내 입술이 여호와를 찬양하리'),
        ('내 평생에 주를 찬양하며', '주의 이름으로 내 손 들리라'),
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
                # pick the largest picture (the score), skip tiny decorations
                area = (sh.width or 0) * (sh.height or 0)
                if area >= best:
                    best = area
                    blob = sh.image.blob
        out.append(blob)
    return out


def process_score(blob, pre_crop=None):
    """Strip background, keep score (notes/lyrics, color or grayscale)."""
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
    mx = np.maximum(np.maximum(r, g), b)
    sat = (mx.astype(np.int16) - mn.astype(np.int16))

    has_trans_corners = (
        img.mode == 'RGBA'
        and a[0, 0] < 16 and a[0, -1] < 16
        and a[-1, 0] < 16 and a[-1, -1] < 16
    )

    if has_trans_corners:
        new_a = np.where(
            mn >= 240, 0,
            np.where(mn >= 200,
                     ((240 - mn.astype(np.int16)).clip(0, 40) * 255 // 40).astype(np.uint8),
                     a)
        ).astype(np.uint8)
        arr[..., 3] = np.minimum(a, new_a)
    else:
        # Embedded bg: strip bright + saturated; keep dark grayscale (notes/lyrics/outline).
        fade = ((200 - mn.astype(np.int16)).clip(0, 40) * 255 // 40).astype(np.uint8)
        new_a = np.where(
            (mn >= 200) | (sat >= 40), 0,
            np.where((mn < 160) & (sat < 25), 255, fade)
        ).astype(np.uint8)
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
