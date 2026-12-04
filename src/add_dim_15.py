"""Добавление размера толщины «15» на эскиз плоской заготовки (оп. 11, 12).

Эскиз — media/image27.png (вид заготовки 40x15 с двумя отверстиями).
Слева добавляется поле PAD px, в нём рисуется вертикальный размер 15 мм
в том же стиле, что и остальные размеры эскизов (линия 4 px, выносные 3 px,
стрелки 22x22, шрифт DejaVu Sans 64 px, надпись повёрнута на 90°).

Ширина картинки увеличивается, поэтому пропорционально правится wp:extent,
чтобы масштаб чертежа не изменился.
"""
import io
import re
import sys
import zipfile

import numpy as np
from PIL import Image, ImageDraw, ImageFont

PAD = 140                      # поле слева, px
IMG = "image27.png"
FONT_PATH = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
FONT_SIZE = 64

LINE_W = 4                     # размерная линия
EXT_W = 3                      # выносная линия
ARROW_L, ARROW_W = 22, 11      # длина стрелки и полуширина
DIM_X = 118                    # ось размерной линии (в системе новой картинки)
EXT_TO = 70                    # до какой x тянутся выносные линии


def add_dimension(png_bytes):
    im = Image.open(io.BytesIO(png_bytes)).convert("L")
    a = np.array(im)
    dark = a < 128
    h, w = dark.shape

    def thick_bands(counts, lim):
        """полосы подряд идущих линий толщиной от 6 px (контур детали)"""
        idx = [i for i, v in enumerate(counts) if v > lim]
        out = []
        for i in idx:
            if out and i - out[-1][-1] <= 1:
                out[-1].append(i)
            else:
                out.append([i])
        return [b for b in out if len(b) >= 6]

    # кромки детали: верхняя и нижняя (толстые горизонтальные линии)
    rb = thick_bands(dark.sum(axis=1), 0.5 * w)
    y_top, y_bot = rb[0][0], rb[-1][-1]
    cb = thick_bands(dark.sum(axis=0), 0.4 * h)
    x_left = cb[0][0]

    canvas = Image.new("L", (w + PAD, h), 255)
    canvas.paste(im, (PAD, 0))
    d = ImageDraw.Draw(canvas)

    xl = x_left + PAD - 4
    for y in (y_top, y_bot):                       # выносные линии
        d.rectangle([EXT_TO, y - EXT_W // 2, xl, y + EXT_W // 2], fill=0)

    d.rectangle([DIM_X - LINE_W // 2, y_top, DIM_X + LINE_W // 2, y_bot], fill=0)

    d.polygon([(DIM_X, y_top), (DIM_X - ARROW_W, y_top + ARROW_L),
               (DIM_X + ARROW_W, y_top + ARROW_L)], fill=0)
    d.polygon([(DIM_X, y_bot), (DIM_X - ARROW_W, y_bot - ARROW_L),
               (DIM_X + ARROW_W, y_bot - ARROW_L)], fill=0)

    font = ImageFont.truetype(FONT_PATH, FONT_SIZE)
    txt = Image.new("L", (200, 100), 255)
    td = ImageDraw.Draw(txt)
    td.text((100, 50), "15", font=font, fill=0, anchor="mm")
    bbox = txt.getbbox()
    txt = txt.crop(bbox).rotate(90, expand=True)
    ty = (y_top + y_bot) // 2
    tx = DIM_X - LINE_W // 2 - 18 - txt.width // 2
    canvas.paste(txt, (tx - txt.width // 2, ty - txt.height // 2))

    buf = io.BytesIO()
    canvas.save(buf, format="PNG", optimize=True)
    return buf.getvalue(), (w + PAD) / w


def patch(path):
    zin = zipfile.ZipFile(path)
    parts = {n: zin.read(n) for n in zin.namelist()}
    infos = zin.infolist()
    zin.close()

    key = "word/media/" + IMG
    if key not in parts:
        print("  нет", key)
        return
    new, scale = add_dimension(parts[key])
    parts[key] = new
    print("  %s: размер 15 добавлен, ширина x%.3f" % (IMG, scale))

    doc = parts["word/document.xml"].decode()
    rels = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"',
                           parts["word/_rels/document.xml.rels"].decode()))
    rids = {rid for rid, t in rels.items() if t.endswith(IMG)}

    def repl(m):
        blk = m.group(0)
        rid = re.search(r'r:embed="(rId\d+)"', blk)
        if not rid or rid.group(1) not in rids:
            return blk
        cx, cy = re.search(r'<wp:extent cx="(\d+)" cy="(\d+)"', blk).groups()
        ncx = int(int(cx) * scale)
        blk = blk.replace('cx="%s" cy="%s"' % (cx, cy), 'cx="%d" cy="%s"' % (ncx, cy), 1)
        blk = re.sub(r'(<a:ext cx=")%s(" cy="%s")' % (cx, cy),
                     r'\g<1>%d\g<2>' % ncx, blk, count=1)
        print("    extent: %.2f -> %.2f см" % (int(cx) / 360000, ncx / 360000))
        return blk

    doc = re.sub(r'<wp:inline.*?</wp:inline>', repl, doc, flags=re.S)
    parts["word/document.xml"] = doc.encode()

    zout = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED)
    for it in infos:
        zout.writestr(it, parts[it.filename])
    zout.close()


if __name__ == "__main__":
    for f in sys.argv[1:] or ["УП 04 — Технологический процесс (листы 22-25).docx",
                              "УП 04 ЗАВОДОВСКАЯ ФИНАЛ.docx"]:
        print(f)
        patch(f)
