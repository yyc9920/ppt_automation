#!/usr/bin/env python3
"""Build 2026-05-17 worship PPT."""
import copy, io, os, re, zipfile
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.dml.color import RGBColor
from lxml import etree
from PIL import Image, ImageChops
import numpy as np

TEMPLATE = 'TEMPLATE.pptx'
SRC_DIR = 'ppt/2026-05-16'
OUT = 'result/2026-05-17_예사모.pptx'

# (filename, extraction-mode 'pic'|'bg', lyrics list)
SONGS = [
    # 1. 지금은 엘리야 때처럼 (12 slides)
    ('지금은엘리야때처럼_Wide.pptx', 'pic', [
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
    # 2. 주만의지해 (8 slides, bg-image mode)
    ('주만의지해.pptx', 'bg', [
        ('의지했던 모든 것 변해가고', '억울한 마음은 커져가네'),
        ('부끄럼 없이 살고 싶은 맘', '주님 아시네'),
        ('모든 일을 선으로 이겨내고', '죄의 유혹을 따르지 않네'),
        ('나를 구원하신 영원한 그 사랑', '크신 그 은혜 날 붙드시네'),
        ('주어진 내 삶이 작게만 보여도', '선하신 주 나를 이끄심 보네'),
        ('중심을 보시는 주님만 따르네', '날 택하신 주만 의지해'),
        ('보이는 상황에 무너질지라도', '예수 능력이 나를 붙드네'),
        ('보이지 않아도 주님만 따르네', '내 평생 주님을 노래하리라'),
    ]),
    # 3. 우리 주 하나님 (16 slides)
    ('우리 주 하나님.pptx', 'pic', [
        ('우리 주 하나님', '큰 영광과 존귀를'),
        ('받기에 합당하신', '지금 여기 계신 하나님'),
        ('온 천지 만물을', '지으시고 다스리는'),
        ('큰 권능과 능력으로', '주의 말씀 이루시리'),
        ('거룩 거룩하다', '거룩하다 주 하나님'),
        ('곧 전능하신 이여', '하나님 나라 임하네'),
        ('주 임재하실 때', '모든 만물 경배하리'),
        ('어둠 권세 물러가네', '오셔서 다스리소서'),
        ('거룩 거룩하다', '거룩하다 주 하나님'),
        ('곧 전능하신 이여', '하나님 나라 임하네'),
        ('어제도 계셨고 오늘도 계시며', '이제 곧 오실 우리 왕'),
        ('어제도 계셨고 오늘도 계시며', '이제 곧 오실 우리 왕'),
        ('어제도 계셨고 오늘도 계시며', '이제 곧 오실 우리 왕'),
        ('어제도 계셨고 오늘도 계시며', '이제 곧 오실 우리 왕'),
        ('거룩 거룩하다', '거룩하다 주 하나님'),
        ('곧 전능하신 이여', '하나님 나라 임하네'),
    ]),
    # 4. 그 크신 하나님의 사랑 (12 slides)
    ('그크신하나님의사랑_Wide.pptx', 'pic', [
        ('그 크신 하나님의 사랑', '말로다 형용 못하네'),
        ('저 높고 높은 별을 넘어', '이 낮고 낮은 땅위에'),
        ('죄 범한 영혼 구하려 그 아들 보내사', '화목제로 삼으시고 죄 용서하셨네'),
        ('하나님 크신 사랑은 측량 다 못하며', '영원히 변치 않는 사랑 성도여 찬양하세'),
        ('괴로운 시절 지나가고', '땅위의 영화 쇠할 때'),
        ('주 믿지 않던 영혼들은', '큰소리 외쳐 울어도'),
        ('주 믿는 성도들에게 큰 사랑 베푸사', '우리의 죄 사했으니 그 은혜 잊을까'),
        ('하나님 크신 사랑은 측량 다 못하며', '영원히 변치 않는 사랑 성도여 찬양하세'),
        ('하늘을 두루마리 삼고', '바다를 먹물 삼아도'),
        ('한없는 하나님의 사랑', '다 기록할 수 없겠네'),
        ('하나님의 크신 사랑 그 어찌 다 쓸까', '저 하늘 높이 쌓아도 채우지 못하리'),
        ('하나님 크신 사랑은 측량 다 못하며', '영원히 변치 않는 사랑 성도여 찬양하세'),
    ]),
]

SLIDE_W = 12192000
SLIDE_H = 6858000
# TextBox 6 bottom (116418 + 1200329 = 1316747); place staff flush below it.
TOPBAR_H = 1316747
PIC_AREA_TOP = TOPBAR_H
PIC_AREA_BOTTOM = SLIDE_H - 200000
PIC_AREA_H = PIC_AREA_BOTTOM - PIC_AREA_TOP
PIC_AREA_W = SLIDE_W - 400000
PIC_AREA_X = 200000

NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'


def extract_bg_images(path):
    out = []
    with zipfile.ZipFile(path) as z:
        slide_files = sorted(
            [n for n in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml$', n)],
            key=lambda n: int(re.search(r'slide(\d+)\.xml', n).group(1))
        )
        for sf in slide_files:
            base = sf.split('/')[-1]
            rels = z.read(f'ppt/slides/_rels/{base}.rels').decode()
            xml = z.read(sf).decode()
            m = re.search(r'<p:bg>.*?r:embed="(rId\d+)"', xml, re.S)
            if not m:
                out.append(None)
                continue
            rid = m.group(1)
            tgt = re.search(rf'Id="{rid}"[^>]*Target="([^"]+)"', rels).group(1)
            mp = 'ppt/' + tgt.replace('../', '')
            out.append(z.read(mp))
    return out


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


def autocrop_white(blob):
    """Pixel-level alpha: keep dark grayscale (notes/text), drop everything else.
    Never crops by row/col — preserves all lyric/note characters intact."""
    img = Image.open(io.BytesIO(blob))
    if img.mode in ('RGBA', 'LA') or (img.mode == 'P' and 'transparency' in img.info):
        bg_img = Image.new('RGB', img.size, (255, 255, 255))
        bg_img.paste(img.convert('RGBA'), mask=img.convert('RGBA').split()[-1])
        img = bg_img
    else:
        img = img.convert('RGB')
    arr = np.asarray(img, dtype=np.int16)
    r, g, b = arr[..., 0], arr[..., 1], arr[..., 2]
    mn = np.minimum(np.minimum(r, g), b)
    sat = np.maximum(np.maximum(r, g), b) - mn
    # Opaque: dark & near-grayscale (lyric text, staff lines, notes).
    # Transparent: bright (paper/sky/pale bg) OR saturated (painting/meadow/colored title).
    alpha = np.where(
        (mn >= 200) | (sat >= 40), 0,
        np.where((mn < 160) & (sat < 25), 255, ((200 - mn).clip(0, 40) * 255 // 40))
    ).astype(np.uint8)
    rgba = np.dstack([arr.astype(np.uint8), alpha])
    img2 = Image.fromarray(rgba, 'RGBA')
    bbox = img2.getbbox()
    if bbox:
        pad = 8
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
        for sh in tpl.slides[0].shapes:
            if sh.name == 'TextBox 6':
                _TEMPLATE_TEXTBOX6 = sh._element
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


def add_picture_centered(slide, blob):
    blob, src_w, src_h = autocrop_white(blob)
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
    template_slide = prs.slides[0]
    initial = len(prs.slides._sldIdLst)
    total = 0
    for fn, mode, lyrics in SONGS:
        path = os.path.join(SRC_DIR, fn)
        if mode == 'bg':
            imgs = extract_bg_images(path)
        else:
            imgs = extract_pic_images(path)
        assert len(imgs) == len(lyrics), f'{fn}: {len(imgs)} imgs vs {len(lyrics)} lyrics'
        for blob, (l1, l2) in zip(imgs, lyrics):
            if blob is None:
                continue
            slide = duplicate_slide(prs, template_slide)
            remove_template_score_placeholder(slide)
            set_lyric_text(slide, l1, l2)
            add_picture_centered(slide, blob)
            total += 1
        print(f'{fn}: {len(imgs)} slides')

    # Drop original template slide(s).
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
