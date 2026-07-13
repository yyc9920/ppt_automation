#!/usr/bin/env python3
"""Build 2026-06-28 worship PPT (예사모).

Songs:
  1. 주의 친절한 팔에 안기세 (찬송가)  — cwy0675 Wide PPT, WHITE bg, 9 slides
  2. 깊어진 삶을 주께 (마커스워십, E key) — user-provided PPT, BLACK bg, 8 slides

Score transparency handles two source backgrounds:
  - white bg : brightness rule (opaque mn<165, transp mn>=205, fade)
  - black bg : keep dark pixels only inside dilated white-paper region; drop
               white paper AND surrounding black bg. No row/col crop.
"""
import copy, io, os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from PIL import Image
import numpy as np
from scipy import ndimage

MINI_TITLE_RGB = RGBColor(0x8B, 0x2E, 0x16)  # maroon, matches song1 burned title

TEMPLATE = 'TEMPLATE.pptx'
SRC_DIR = 'ppt/2026-06-27'
OUT = 'result/2026-06-28_예사모.pptx'
BG_PATH = os.environ.get('BG_PATH', '')  # optional full-slide background image

SONGS = [
    # (file, bg_mode, mini_title, [(line1, line2), ...])
    #   mini_title=None : source image already has a burned-in title
    #   mini_title="..." : draw a top-left mini title text box (song2 lacks one)
    ('주의 친절한 팔에 안기세.pptx', 'white', None, [
        ('주의 친절한 팔에 안기세', '우리 맘이 평안하리니'),
        ('항상 기쁘고 복이 되겠네', '영원하신 팔에 안기세'),
        ('주의 팔에 그 크신 팔에 안기세', '주의 팔에 영원하신 팔에 안기세'),
        ('날이 갈수록 주의 사랑이', '두루 광명하게 비치고'),
        ('천성 가는 길 편히 가리니', '영원하신 팔에 안기세'),
        ('주의 팔에 그 크신 팔에 안기세', '주의 팔에 영원하신 팔에 안기세'),
        ('주의 보좌로 나아갈 때에', '기뻐 찬미 소리 외치고'),
        ('겁과 두려움 없어지리니', '영원하신 팔에 안기세'),
        ('주의 팔에 그 크신 팔에 안기세', '주의 팔에 영원하신 팔에 안기세'),
    ]),
    ('은혜로 날 보듬으시고 (깊어진 삶을 주께).pptx', 'black', '깊어진 삶을 주께', [
        ('은혜로 날 보듬으시고', '사랑으로 품어 주셔도'),
        ('내 마음 한 자락도 지키지 못하는', '이 모습 부끄럽습니다'),
        ('따스한 곁을 내어 주신', '주님 앞에 나아갑니다'),
        ('표현 못할 긍휼로 나를 붙드시는', '주 이름만 바라봅니다'),
        ('매일 마주한 슬픔을 견뎌 나가며', '주 예수의 마음을 닮아 가네'),
        ('두려운 걸음마다 주가 동행하니', '주 의지하며 오늘을 걷네'),
        ('주의 신실한 소망을 깊이 담으며', '주 예수의 풍요를 채워가네'),
        ('하나님의 자녀로 명예 지켜가며', '깊어진 삶을 주께 드리네'),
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
    """alpha from brightness: opaque mn<LO, transparent mn>=HI, fade between.
    region (bool mask) optional: outside region forced transparent."""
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
        # Score sits on a white paper band inside black margins. Keep only the
        # white-paper region (dilated) so black bg is dropped while dark
        # notes/lyrics ON the white band survive. No row/col crop.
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
    """Top-left mini title (♬ <text>), matching song1's burned-in title look."""
    x = Emu(228600)              # ~0.25"
    y = Emu(PIC_AREA_TOP + 60000)  # just below the top bar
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
