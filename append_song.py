#!/usr/bin/env python3
"""Append "주만 의지해" slides to existing 2026-05-10 result PPTX."""
import copy, io, os
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.dml.color import RGBColor
from lxml import etree
from PIL import Image, ImageChops

RESULT = 'result/2026-05-10_예사모.pptx'
SRC = 'ppt/2026-05-09/주만 의지해(와이드).pptx'

LYRICS = [
    ('의지했던 모든 것 변해가고', '억울한 마음은 커져가네'),
    ('부끄럼 없이 살고 싶은 맘', '주님 아시네'),
    ('모든 일을 선으로 이겨내고', '죄의 유혹을 따르지 않네'),
    ('나를 구원하신 영원한 그 사랑', '크신 그 은혜 날 붙드시네'),
    ('주어진 내 삶이 작게만 보여도', '선하신 주 나를 이끄심 보네'),
    ('중심을 보시는 주님만 따르네', '날 택하신 주만 의지해'),
    ('보이는 상황에 무너질지라도', '예수 능력이 나를 붙드네'),
    ('보이지 않아도 주님만 따르네', '내 평생 주님을 노래하리라'),
]

SLIDE_W = 12192000
SLIDE_H = 6858000
TOPBAR_H = 1578318
PIC_AREA_TOP = TOPBAR_H + 100000
PIC_AREA_BOTTOM = SLIDE_H - 200000
PIC_AREA_H = PIC_AREA_BOTTOM - PIC_AREA_TOP
PIC_AREA_W = SLIDE_W - 400000
PIC_AREA_X = 200000

NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'


def extract_pictures(path):
    """Extract per-slide image (stored as slide bgPr blipFill in this source)."""
    import zipfile, re
    pics = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        slide_files = sorted(
            [n for n in names if re.match(r'ppt/slides/slide\d+\.xml$', n)],
            key=lambda n: int(re.search(r'slide(\d+)\.xml', n).group(1))
        )
        for sf in slide_files:
            rels = z.read(f'ppt/slides/_rels/{sf.split("/")[-1]}.rels').decode()
            slide_xml = z.read(sf).decode()
            m = re.search(r'<p:bg>.*?r:embed="(rId\d+)"', slide_xml, re.S)
            if not m:
                continue
            rid = m.group(1)
            tgt = re.search(rf'Id="{rid}"[^>]*Target="([^"]+)"', rels).group(1)
            media_path = 'ppt/' + tgt.replace('../', '')
            blob = z.read(media_path)
            ext = media_path.rsplit('.', 1)[-1].lower()
            from PIL import Image
            im = Image.open(io.BytesIO(blob))
            pics.append((blob, ext, im.size[0], im.size[1]))
    return pics


def autocrop_white(blob):
    img = Image.open(io.BytesIO(blob))
    if img.mode in ('RGBA', 'LA') or (img.mode == 'P' and 'transparency' in img.info):
        bg_img = Image.new('RGB', img.size, (255, 255, 255))
        bg_img.paste(img.convert('RGBA'), mask=img.convert('RGBA').split()[-1])
        img = bg_img
    else:
        img = img.convert('RGB')
    bg = Image.new('RGB', img.size, (255, 255, 255))
    diff = ImageChops.difference(img, bg)
    diff_thresh = diff.point(lambda p: 0 if p < 12 else 255)
    bbox = diff_thresh.getbbox()
    if bbox:
        pad = 8
        l, t, r, b = bbox
        l = max(0, l - pad); t = max(0, t - pad)
        r = min(img.size[0], r + pad); b = min(img.size[1], b + pad)
        img = img.crop((l, t, r, b))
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
                px[x, y] = (r, g, b, int((240 - mn) * 255 / 40))
    out = io.BytesIO()
    rgba.save(out, format='PNG')
    return out.getvalue(), rgba.size[0], rgba.size[1]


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
    nsmap = {'a': NS_A}
    pPr = p_el.find('a:pPr', nsmap)
    if pPr is None:
        pPr = etree.SubElement(p_el, f'{{{NS_A}}}pPr')
        p_el.insert(0, pPr)
    for tag in ('buChar', 'buAutoNum', 'buBlip'):
        for el in pPr.findall(f'a:{tag}', nsmap):
            pPr.remove(el)
    if pPr.find('a:buNone', nsmap) is None:
        etree.SubElement(pPr, f'{{{NS_A}}}buNone')


_TEMPLATE_TEXTBOX6 = None


def _get_template_textbox6():
    global _TEMPLATE_TEXTBOX6
    if _TEMPLATE_TEXTBOX6 is None:
        tpl = Presentation('TEMPLATE.pptx')
        for sh in tpl.slides[0].shapes:
            if sh.name == 'TextBox 6':
                _TEMPLATE_TEXTBOX6 = sh._element
                break
    return _TEMPLATE_TEXTBOX6


def set_lyric_text(slide, line1, line2):
    """Replace existing TextBox 6 with a fresh copy from TEMPLATE.pptx, then set lyric text."""
    nsmap = {'a': NS_A}
    for sh in list(slide.shapes):
        if sh.has_text_frame and sh.name == 'TextBox 6':
            old = sh._element
            parent = old.getparent()
            new = copy.deepcopy(_get_template_textbox6())
            parent.replace(old, new)
            # Replace run texts in the two paragraphs.
            paras = new.findall('.//a:p', nsmap)
            lines = [line1, line2 if line2 else '']
            for i, para in enumerate(paras[:2]):
                runs = para.findall('a:r', nsmap)
                if not runs:
                    continue
                # keep first run, set its text; remove the rest
                t = runs[0].find('a:t', nsmap)
                t.text = lines[i] if i < len(lines) else ''
                for r in runs[1:]:
                    para.remove(r)
            return


def remove_old_score(slide):
    """Remove Picture 3 (the previous song's 악보)."""
    for sh in list(slide.shapes):
        if sh.name == 'Picture 3':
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
    prs = Presentation(RESULT)
    template_slide = prs.slides[0]
    pics = extract_pictures(SRC)
    print(f'extracted {len(pics)} pictures from {SRC}')
    assert len(pics) == len(LYRICS), f'mismatch: {len(pics)} pics vs {len(LYRICS)} lyrics'

    for (blob, ext, w, h), (l1, l2) in zip(pics, LYRICS):
        slide = duplicate_slide(prs, template_slide)
        remove_old_score(slide)
        set_lyric_text(slide, l1, l2)
        add_picture_centered(slide, blob)

    prs.save(RESULT)
    print(f'saved {RESULT} (now {len(prs.slides)} slides)')


if __name__ == '__main__':
    main()
