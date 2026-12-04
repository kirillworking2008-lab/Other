"""Утолщение линий разметки (штрихпунктир/пунктир) на эскизах.

Осевые и линии сгиба на эскизах нарисованы тонкими (2 px) штрихпунктирными
линиями — при печати они почти пропадают. Скрипт находит длинные прерывистые
линии (горизонтальные и вертикальные), которые тянутся почти через весь эскиз,
и утолщает их до GUIDE_PX пикселей, не трогая контур, размерные линии и текст.

Использование:
    python3 src/thicken_guides.py            # обработать docx в репозитории
"""
import io
import re
import sys
import zipfile

import numpy as np
from PIL import Image

GUIDE_PX = 5          # итоговая толщина линии разметки, px
MIN_RUNS = 12         # минимум штрихов в линии (пунктир/штрихпунктир)
MIN_SPAN = 0.55       # доля длины эскиза, которую линия должна перекрывать

MEDIA = ["image%d.png" % i for i in range(17, 28)]


def runs_of(vec):
    """штрихи строки: (число, размах, медиана длины штриха, медиана зазора)"""
    idx = np.flatnonzero(vec)
    if idx.size == 0:
        return 0, 0, 0, 0
    starts = np.r_[idx[0], idx[1:][np.diff(idx) > 1]]
    ends = np.r_[idx[:-1][np.diff(idx) > 1], idx[-1]]
    lens = ends - starts + 1
    gaps = starts[1:] - ends[:-1] - 1
    med_gap = float(np.median(gaps)) if gaps.size else 999.0
    return starts.size, int(idx[-1] - idx[0]), float(np.median(lens)), med_gap


def thicken_axis(dark, axis, out, t=GUIDE_PX):
    """axis=0 — горизонтальные линии (по строкам), axis=1 — вертикальные."""
    m = dark if axis == 0 else dark.T
    o = out if axis == 0 else out.T
    n_lines, n_len = m.shape
    bands = []
    for i in range(n_lines):
        row = m[i]
        if row.sum() < 10:
            continue
        n_runs, span, med_len, med_gap = runs_of(row)
        # пунктир/штрихпунктир: короткие штрихи через заметные промежутки,
        # тянется почти через весь эскиз; текст даёт плотные штрихи с зазором 1-3 px
        if (n_runs >= MIN_RUNS and span >= MIN_SPAN * n_len
                and 3 <= med_gap <= 30 and med_len <= 80):
            if bands and i - bands[-1][-1] <= 2:
                bands[-1].append(i)
            else:
                bands.append([i])
    changed = 0
    for band in bands:
        if len(band) > 4:            # не трогаем толстые (контур)
            continue
        mask = m[band].any(axis=0)
        center = (band[0] + band[-1]) // 2
        lo = max(0, center - (t - 1) // 2)
        hi = min(n_lines, lo + t)
        o[lo:hi] |= mask[None, :]
        changed += 1
    return changed


def process(data):
    im = Image.open(io.BytesIO(data)).convert("L")
    a = np.array(im)
    dark = a < 128
    out = np.zeros_like(dark)
    n1 = thicken_axis(dark, 0, out)
    n2 = thicken_axis(dark, 1, out)
    if n1 + n2 == 0:
        return data, 0
    res = a.copy()
    res[out] = 0
    buf = io.BytesIO()
    Image.fromarray(res).save(buf, format="PNG", optimize=True)
    return buf.getvalue(), n1 + n2


def patch(path):
    zin = zipfile.ZipFile(path)
    parts = {n: zin.read(n) for n in zin.namelist()}
    infos = zin.infolist()
    zin.close()
    for name in MEDIA:
        key = "word/media/" + name
        if key not in parts:
            print("   нет", key)
            continue
        new, n = process(parts[key])
        if n:
            parts[key] = new
            print("   %s: линий разметки утолщено — %d" % (name, n))
    zout = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED)
    for it in infos:
        zout.writestr(it, parts[it.filename])
    zout.close()


if __name__ == "__main__":
    for f in sys.argv[1:] or ["УП 04 — Технологический процесс (листы 22-25).docx",
                              "УП 04 ЗАВОДОВСКАЯ ФИНАЛ.docx"]:
        print(f)
        patch(f)
