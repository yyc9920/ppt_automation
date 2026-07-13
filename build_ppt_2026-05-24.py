#!/usr/bin/env python3
"""Build 2026-05-24 worship PPT."""
import copy, io, os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PIL import Image
import numpy as np

TEMPLATE = 'TEMPLATE.pptx'
SRC_DIR = 'ppt/2026-05-24'
OUT = 'result/2026-05-24_예사모.pptx'

SONGS = [
    # 1. 난 예수가 좋다오 (12)
    ('많은 사람들 참된 진리를 모른 채 (예수가 좋다오)_Wide.pptx', None, [
        ('많은 사람들 참된 진리를 모른 채', '주님 곁을 떠나갔지만'),
        ('내가 만난 주님은 참 사랑이었고', '진리였고 소망이었소'),
        ('난 예수가 좋다오', '난 예수가 좋다오'),
        ('주를 사랑한다던 베드로 고백처럼', '난 예수를 사랑한다오'),
        ('무거운 짐 진 자 다 내게로 오라', '내가 너를 쉬게 하리라'),
        ('이 길만이 생명의 길 참 복된 길이라', '항상 내게 들려주셨소'),
        ('난 예수가 좋다오', '난 예수가 좋다오'),
        ('주를 사랑한다던 베드로 고백처럼', '난 예수를 사랑한다오'),
        ('그대가 만일 참된 행복을 찾거든', '예수님을 만나보세요'),
        ('그분으로 인하여 참 평안을 얻으면', '나와 같이 고백할 거요'),
        ('난 예수가 좋다오', '난 예수가 좋다오'),
        ('주를 사랑한다던 베드로 고백처럼', '난 예수를 사랑한다오'),
    ]),
    # 2. 나는 믿네 (7)
    ('나는 믿네_Wide.pptx', None, [
        ('내게 허락하신 시련을 통해', '나의 믿음 더욱 강하게 자라나고'),
        ('험한 산과 골짜기 지나는 동안', '주께 더 가까이 나를 이끄시네'),
        ('내가 겪는 시험이 어렵고 힘겨워도', '내 주님보다 크지 않네'),
        ('내 앞에 바다가 갈라지지 않으면', '주가 나로 바다 위 걷게 하리'),
        ('나는 믿네 주의 능력으로', '내 삶 새롭게 되리'),
        ('나는 믿네 주의 능력으로', '담대히 나아가리라'),
        ('주와 함께 싸워 승리하리라', '날마다 믿음으로 나 살아가리'),
    ]),
    # 3. 예수 예수 예수 (15) — embedded bg, crop top portion (score region only).
    ('예수 예수 예수(검).pptx', (0.0, 0.62), [
        ('주님을 사랑하는 그 기쁨을', '그 즐거움을 빼앗기지 않게 하소서'),
        ('주님을 사랑하는 그 기쁨을', '그 즐거움을 빼앗기지 않게 하소서'),
        ('예수 예수 예수 예수', '주님을 사랑합니다'),
        ('예수 예수 예수 예수', '주님을 사랑합니다'),
        ('호산나 호산나', '어서 오소서 (우리왕)'),
        ('호산나 호산나', '어서 오소서 우리왕'),
        ('예수 예수 예수 예수', '주님을 사랑합니다'),
        ('예수 예수 예수 예수', '주님을 사랑합니다'),
        ('예수 예수 예수 예수', '주님을 사랑합니다'),
        ('예수 예수 예수 예수', '주님을 사랑합니다'),
        ('오직 예수 이름에 능력 있네', '예수 이름에 치유 있네'),
        ('예수 이름에 권세 있네', '오직 예수 이름에 회복 있네'),
        ('예수 이름에 자유 있네', '예수 이름에 구원 있네'),
        ('예수 예수 예수 예수', '주님을 사랑합니다'),
        ('예수 예수 예수 예수', '주님을 사랑합니다'),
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
        for sh in slide.shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                blob = sh.image.blob
                break
        out.append(blob)
    return out


def process_score(blob, pre_crop=None):
    """Strip background, keep score (notes/lyrics, color or grayscale).
    Auto-detects: RGBA with transparent corners → score-only (just punch white).
    RGB or fully-opaque → embedded bg (strip by saturation/brightness).
    pre_crop: optional (top, bottom) fractions to crop vertically before processing."""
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

    # Detect mode: corners transparent → score-only (preserve colored lyrics).
    has_trans_corners = (
        img.mode == 'RGBA'
        and a[0, 0] < 16 and a[0, -1] < 16
        and a[-1, 0] < 16 and a[-1, -1] < 16
    )

    if has_trans_corners:
        # Score-only: punch white (paper) to transparent; keep all colored/dark content.
        new_a = np.where(
            mn >= 240, 0,
            np.where(mn >= 200,
                     ((240 - mn.astype(np.int16)).clip(0, 40) * 255 // 40).astype(np.uint8),
                     a)
        ).astype(np.uint8)
        arr[..., 3] = np.minimum(a, new_a)
    else:
        # Embedded bg: strip bright + saturated; keep dark grayscale (notes/lyrics).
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
