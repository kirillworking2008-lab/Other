"""Увеличение цифр на размерах эскизов ТП (чтобы читались при печати).

Текст на эскизах — растр внутри PNG, поэтому цифры «перерисовываются»:
находятся связные компоненты-глифы, стираются и вставляются обратно
увеличенными (с сохранением сглаживания) вокруг того же центра.

Масштаб считается от физического размера эскиза в документе: целевая высота
цифры TARGET_MM (мм на листе), но не более MAX_SCALE.
"""
import io
import re
import sys
import zipfile

import numpy as np
from PIL import Image

TARGET_MM = 2.8        # желаемая высота цифры на листе, мм
MAX_SCALE = 2.0
MIN_SCALE = 1.05
TEXT_H_MAX = 80        # максимальная высота глифа, px
TEXT_W_MAX = 110
MERGE_PAD = 16         # объединение глифов в одну надпись
MIN_H = 7              # ниже — штрихи пунктира, а не текст


def label_components(dark):
    """разметка связных компонент (8-связность), возвращает (метки, число)"""
    h, w = dark.shape
    lab = np.zeros((h, w), np.int32)
    cur = 0
    stack = []
    for y0 in range(h):
        row = dark[y0]
        for x0 in np.flatnonzero(row & (lab[y0] == 0)):
            if lab[y0, x0]:
                continue
            cur += 1
            stack.append((y0, x0))
            lab[y0, x0] = cur
            while stack:
                y, x = stack.pop()
                for dy in (-1, 0, 1):
                    yy = y + dy
                    if yy < 0 or yy >= h:
                        continue
                    for dx in (-1, 0, 1):
                        xx = x + dx
                        if xx < 0 or xx >= w:
                            continue
                        if dark[yy, xx] and lab[yy, xx] == 0:
                            lab[yy, xx] = cur
                            stack.append((yy, xx))
    return lab, cur


def text_groups(dark):
    lab, n = label_components(dark)
    allb = {}
    cand = {}
    for i in range(1, n + 1):
        ys, xs = np.where(lab == i)
        if ys.size == 0:
            continue
        b = (ys.min(), xs.min(), ys.max(), xs.max())
        allb[i] = b
        h = b[2] - b[0] + 1
        w = b[3] - b[1] + 1
        fill = ys.size / float(h * w)
        aspect = max(h / float(w), w / float(h))
        if (MIN_H <= h <= TEXT_H_MAX and 4 <= w <= TEXT_W_MAX and ys.size >= 20
                and fill < 0.8 and aspect < 3.5
                and not (h < 9 and fill > 0.9)):
            cand[i] = b
    if not cand:
        return [], lab, {}
    items = list(cand.items())
    used = [False] * len(items)
    groups = []
    for i, (idx, b) in enumerate(items):
        if used[i]:
            continue
        used[i] = True
        box = list(b)
        h0 = b[2] - b[0] + 1
        changed = True
        while changed:
            changed = False
            for j, (idx2, b2) in enumerate(items):
                if used[j]:
                    continue
                h2 = b2[2] - b2[0] + 1
                if not (0.4 <= h2 / float(h0) <= 2.5):
                    continue
                if (b2[1] - MERGE_PAD <= box[3] and box[1] - MERGE_PAD <= b2[3]
                        and b2[0] - MERGE_PAD <= box[2] and box[0] - MERGE_PAD <= b2[2]):
                    used[j] = True
                    box = [min(box[0], b2[0]), min(box[1], b2[1]),
                           max(box[2], b2[2]), max(box[3], b2[3])]
                    changed = True
        h = box[2] - box[0] + 1
        w = box[3] - box[1] + 1
        if max(h, w) > 14 * max(1, min(h, w)):
            continue
        pad = 8
        ids = [k for k, bb in allb.items()
               if bb[0] >= box[0] - pad and bb[1] >= box[1] - pad
               and bb[2] <= box[2] + pad and bb[3] <= box[3] + pad]
        # рамка надписи — по всем её глифам (запятая/точка могут выходить за неё)
        for k in ids:
            bb = allb[k]
            box = [min(box[0], bb[0]), min(box[1], bb[1]),
                   max(box[2], bb[2]), max(box[3], bb[3])]
        groups.append((ids, box))
    return groups, lab, allb


def nearest(other, box, limit=90):
    """расстояния до ближайших линий/деталей сверху, снизу, слева, справа"""
    h, w = other.shape
    top, bot, left, right = limit, limit, limit, limit
    for dy in range(1, limit):
        if box[0] - dy >= 0 and other[box[0] - dy, box[1]:box[3] + 1].any():
            top = dy
            break
    for dy in range(1, limit):
        if box[2] + dy < h and other[box[2] + dy, box[1]:box[3] + 1].any():
            bot = dy
            break
    for dx in range(1, limit):
        if box[1] - dx >= 0 and other[box[0]:box[2] + 1, box[1] - dx].any():
            left = dx
            break
    for dx in range(1, limit):
        if box[3] + dx < w and other[box[0]:box[2] + 1, box[3] + dx].any():
            right = dx
            break
    return top, bot, left, right


def enlarge(a, dark, groups, lab, scale):
    ink = 255 - a.astype(np.float32)
    out = a.copy()
    text_mask = np.zeros_like(dark)
    for ids, box in groups:
        text_mask |= np.isin(lab, ids)
    other = dark & ~text_mask

    for ids, box in groups:
        mask = np.isin(lab, ids)
        # захватываем и сглаженные пиксели вокруг глифов, иначе остаётся «призрак»
        halo = mask.copy()
        for _ in range(2):
            h2 = halo.copy()
            h2[1:, :] |= halo[:-1, :]
            h2[:-1, :] |= halo[1:, :]
            h2[:, 1:] |= halo[:, :-1]
            h2[:, :-1] |= halo[:, 1:]
            halo = h2
        # в патч берём и сглаженные пиксели (иначе у запятых теряется хвостик)
        patch = np.where(halo, ink, 0.0)[box[0]:box[2] + 1, box[1]:box[3] + 1]
        out[halo & (ink > 8)] = 255

        h, w = patch.shape

        top, bot, left, right = nearest(other, box)
        # сколько места есть, чтобы надпись не налезала на линии
        if w >= h:
            room = (h + max(top, bot) - 8) / float(h)
        else:
            room = (w + max(left, right) - 8) / float(w)
        k = min(scale, room)
        if k < 1.15:                    # места нет — оставляем как есть
            out[mask] = a[mask]
            continue
        nh, nw = max(1, int(round(h * k))), max(1, int(round(w * k)))
        im = Image.fromarray(patch.astype(np.uint8)).resize((nw, nh), Image.LANCZOS)
        up = np.array(im, np.float32)

        if w >= h:                      # обычный текст — растём от ближайшей линии
            y0 = box[2] - nh + 1 if bot <= top else box[0]
            x0 = box[1] - (nw - w) // 2
        else:                           # повёрнутый текст
            x0 = box[3] - nw + 1 if right <= left else box[1]
            y0 = box[0] - (nh - h) // 2

        y0 = max(0, min(out.shape[0] - nh, y0))
        x0 = max(0, min(out.shape[1] - nw, x0))
        y1, x1 = min(out.shape[0], y0 + nh), min(out.shape[1], x0 + nw)
        up = up[:y1 - y0, :x1 - x0]
        reg = out[y0:y1, x0:x1].astype(np.float32)
        out[y0:y1, x0:x1] = np.clip(np.minimum(reg, 255 - up), 0, 255).astype(np.uint8)
    return out


def part_box(dark):
    """габарит детали по толстым линиям контура"""
    h, w = dark.shape

    def bands(counts, lim, minlen):
        idx = [i for i, v in enumerate(counts) if v > lim]
        out = []
        for i in idx:
            if out and i - out[-1][-1] <= 1:
                out[-1].append(i)
            else:
                out.append([i])
        return [b for b in out if len(b) >= minlen]

    rb = bands(dark.sum(axis=1), 0.5 * w, 5)
    cb = bands(dark.sum(axis=0), 0.4 * h, 5)
    if not rb or not cb:
        return None
    return cb[0][0], rb[0][0], cb[-1][-1], rb[-1][-1]


def process(png, px_per_mm):
    a = np.array(Image.open(io.BytesIO(png)).convert("L"))
    dark = a < 128
    groups, lab, allb = text_groups(dark)
    if not groups:
        return png, 0, 1.0
    # размер глифа = max(высота, ширина) — так одинаково меряются и повёрнутые цифры
    sizes = [max(b[2] - b[0] + 1, b[3] - b[1] + 1) for b in allb.values()
             if 7 <= b[2] - b[0] + 1 <= TEXT_H_MAX
             and 4 <= b[3] - b[1] + 1 <= TEXT_W_MAX
             and max(b[2] - b[0] + 1, b[3] - b[1] + 1) >= 12]
    if not sizes:
        return png, 0, 1.0
    h_px = float(np.median(sizes))

    # выноски с пояснениями (Ø3,1 / 2 отв.) в правом нижнем углу не увеличиваем
    H, W = dark.shape
    keep = []
    for ids, b in groups:
        cxg = (b[1] + b[3]) / 2.0
        cyg = (b[0] + b[2]) / 2.0
        if cxg > 0.85 * W and cyg > 0.75 * H:
            continue
        keep.append((ids, b))
    groups = keep
    cur_mm = h_px / px_per_mm
    scale = TARGET_MM / cur_mm
    scale = min(MAX_SCALE, max(MIN_SCALE, scale))
    if scale <= MIN_SCALE:
        return png, len(groups), 1.0
    res = enlarge(a, dark, groups, lab, scale)
    buf = io.BytesIO()
    Image.fromarray(res).save(buf, format="PNG", optimize=True)
    return buf.getvalue(), len(groups), scale


def patch(path):
    zin = zipfile.ZipFile(path)
    parts = {n: zin.read(n) for n in zin.namelist()}
    infos = zin.infolist()
    zin.close()

    doc = parts["word/document.xml"].decode()
    rels = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"',
                           parts["word/_rels/document.xml.rels"].decode()))
    # ширина картинки на листе (см) -> px/mm
    widths = {}
    for m in re.finditer(r'<wp:inline.*?</wp:inline>', doc, re.S):
        blk = m.group(0)
        rid = re.search(r'r:embed="(rId\d+)"', blk)
        ext = re.search(r'<wp:extent cx="(\d+)"', blk)
        if not rid or not ext:
            continue
        name = rels.get(rid.group(1), "")
        if not name.endswith(".png"):
            continue
        cm = int(ext.group(1)) / 360000
        widths[name] = max(widths.get(name, 0), cm)

    for name, cm in sorted(widths.items()):
        key = "word/" + name
        if key not in parts:
            continue
        im = Image.open(io.BytesIO(parts[key]))
        px_per_mm = im.size[0] / (cm * 10.0)
        new, ngrp, scale = process(parts[key], px_per_mm)
        if scale > 1.0:
            parts[key] = new
            print("   %-22s %d надписей, x%.2f (было %.1f мм, стало %.1f мм)"
                  % (name.split('/')[-1], ngrp, scale,
                     0, 0))
        else:
            print("   %-22s %d надписей — уже достаточно крупно" % (name.split('/')[-1], ngrp))

    zout = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED)
    for it in infos:
        zout.writestr(it, parts[it.filename])
    zout.close()


if __name__ == "__main__":
    for f in sys.argv[1:] or ["УП 04 — Технологический процесс (листы 22-25).docx",
                              "УП 04 ЗАВОДОВСКАЯ ФИНАЛ.docx"]:
        print(f)
        patch(f)
