#!/usr/bin/env python3
"""Extract per-slide score images from each source PPTX."""
import io, os, re, zipfile
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

SRC_DIR = 'ppt/2026-05-16'
OUT_DIR = 'ppt/2026-05-16/imgs'
SONGS = [
    ('eli', '지금은엘리야때처럼_Wide.pptx', 'picture'),
    ('chu', '주만의지해.pptx', 'bg'),
    ('woo', '우리 주 하나님.pptx', 'picture'),
    ('keu', '그크신하나님의사랑_Wide.pptx', 'picture'),
]


def extract_bg(path, key):
    pics = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        slide_files = sorted(
            [n for n in names if re.match(r'ppt/slides/slide\d+\.xml$', n)],
            key=lambda n: int(re.search(r'slide(\d+)\.xml', n).group(1))
        )
        for i, sf in enumerate(slide_files):
            base = sf.split('/')[-1]
            rels = z.read(f'ppt/slides/_rels/{base}.rels').decode()
            xml = z.read(sf).decode()
            m = re.search(r'<p:bg>.*?r:embed="(rId\d+)"', xml, re.S)
            if not m:
                continue
            rid = m.group(1)
            tgt = re.search(rf'Id="{rid}"[^>]*Target="([^"]+)"', rels).group(1)
            mp = 'ppt/' + tgt.replace('../', '')
            blob = z.read(mp)
            ext = mp.rsplit('.', 1)[-1].lower()
            out = f'{OUT_DIR}/{key}_{i:02d}.{ext}'
            with open(out, 'wb') as f:
                f.write(blob)
            pics.append(out)
    return pics


def extract_picture(path, key):
    pics = []
    p = Presentation(path)
    for i, slide in enumerate(p.slides):
        for sh in slide.shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                blob = sh.image.blob
                ext = sh.image.ext
                out = f'{OUT_DIR}/{key}_{i:02d}.{ext}'
                with open(out, 'wb') as f:
                    f.write(blob)
                pics.append(out)
                break
    return pics


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    for key, fn, mode in SONGS:
        path = os.path.join(SRC_DIR, fn)
        if mode == 'bg':
            pics = extract_bg(path, key)
        else:
            pics = extract_picture(path, key)
        print(f'{key}: {len(pics)} images')


if __name__ == '__main__':
    main()
