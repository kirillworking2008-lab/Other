"""Эскиз оп. 9 (media/image25.png): размер 29 продлён влево до наружного контура.

Левая выносная линия размера 29 стояла по внутреннему контуру полки (x≈257).
Скрипт переносит её на наружный контур (x≈225) и перерисовывает размерную
линию со стрелкой.
"""
import io
import re
import sys
import zipfile

import numpy as np
from PIL import Image, ImageDraw

IMG = "image25.png"


def shift_dim29(png):
    im = Image.open(io.BytesIO(png)).convert("L")
    a = np.array(im)
    dark = a < 128
    h, w = dark.shape

    # уже сдвинуто? (тёмная выносная у x=225 и пусто у x=257 ниже детали)
    if dark[600, 225] and not dark[600, 257]:
        return png, False

    # геометрия: нижняя кромка детали, размерная линия «29», старая выносная
    rows = [y for y in range(h) if dark[y].sum() > 0.45 * w]
    y_bottom = min(r for r in rows if r > 400)          # 517
    dim_rows = [y for y in range(int(h * 0.85), h) if dark[y].sum() > 0.4 * w]
    y_dim0, y_dim1 = min(dim_rows), max(dim_rows)       # 652..655
    yc = (y_dim0 + y_dim1) // 2

    cols = [x for x in range(w) if dark[y_bottom + 40:y_dim0 - 5, x].sum() > 40]
    x_old = min(cols)                                   # 256
    x_out = min(x for x in range(200, x_old) if dark[100:y_bottom, x].sum() > 200)
    x_new = x_out + 1

    d = ImageDraw.Draw(im)
    # стираем старую выносную и левую часть размерной линии со стрелкой
    d.rectangle([x_old - 3, y_bottom + 5, x_old + 8, y_dim1 + 40], fill=255)
    d.rectangle([x_old - 8, y_dim0 - 8, x_old + 46, y_dim1 + 8], fill=255)
    # новая выносная по наружному контуру
    d.rectangle([x_new, y_bottom + 5, x_new + 3, y_dim1 + 14], fill=0)
    # размерная линия до новой выносной
    d.rectangle([x_new, y_dim0, x_old + 45, y_dim1], fill=0)
    # стрелка остриём влево
    tip, ln, hw = x_new, 26, 7
    d.polygon([(tip, yc), (tip + ln, yc - hw), (tip + ln, yc + hw)], fill=0)

    buf = io.BytesIO()
    im.save(buf, format="PNG", optimize=True)
    return buf.getvalue(), True


def patch(path):
    zin = zipfile.ZipFile(path)
    parts = {n: zin.read(n) for n in zin.namelist()}
    infos = zin.infolist()
    zin.close()
    key = "word/media/" + IMG
    if key not in parts:
        print("  нет", key)
        return
    new, done = shift_dim29(parts[key])
    print("  %s: %s" % (IMG, "сдвинуто" if done else "уже сдвинуто"))
    if done:
        parts[key] = new
        zout = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED)
        for it in infos:
            zout.writestr(it, parts[it.filename])
        zout.close()


if __name__ == "__main__":
    for f in sys.argv[1:] or ["УП 04 — Технологический процесс (листы 22-25).docx",
                              "УП 04 ЗАВОДОВСКАЯ ФИНАЛ.docx"]:
        print(f)
        patch(f)
