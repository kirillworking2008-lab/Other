# -*- coding: utf-8 -*-
"""Добавляет эскиз «вид сверху» вторым изображением в ячейки «Эскиз»
последних N операций таблицы ТП (по умолчанию — двух последних).

Ничего, кроме этих ячеек, не меняется.
"""
import re
import shutil
import zipfile

SRC = "Отчёт по УП.04 Клячин-Запорная скоба.docx"
DST = "Отчёт по УП.04 Клячин-Запорная скоба.docx"
PNG = "skoba/tp_new/02_view_top.png"
WIDTH_MM = 28.0      # ширина каждого из двух эскизов в ячейке (мм)
LAST_STEPS = 2
DESCR = "Вид сверху детали на белом фоне (эскиз)"
CLEAR_FIRST = True   # первый эскиз подгоняем под ту же ширину

EMU_MM = 36000.0


def main():
    zin = zipfile.ZipFile(SRC)
    names = zin.namelist()
    data = {n: zin.read(n) for n in names}
    zin.close()

    # --- новая картинка в media ----------------------------------------------
    media = [n for n in names if re.match(r"word/media/[^/]+$", n)]
    media_name = "word/media/tp_view_top_1.png"
    k = 1
    while media_name in data:
        k += 1
        media_name = f"word/media/tp_view_top_{k}.png"
    data[media_name] = open(PNG, "rb").read()

    # --- связь в document.xml.rels -------------------------------------------
    rels = data["word/_rels/document.xml.rels"].decode("utf-8")
    ids = [int(i) for i in re.findall(r'Id="rId(\d+)"', rels)]
    new_id = max(ids) + 1
    rels = rels.replace(
        "</Relationships>",
        f'<Relationship Id="rId{new_id}" Type="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships/image" Target="'
        + media_name.replace("word/", "")
        + '"/></Relationships>',
    )
    data["word/_rels/document.xml.rels"] = rels.encode("utf-8")

    # --- правка таблицы ------------------------------------------------------
    doc = data["word/document.xml"].decode("utf-8")
    ti, tj = doc.find("<w:tbl "), doc.find("</w:tbl>")
    tbl = doc[ti:tj]

    rows = list(re.finditer(r"<w:tr\b.*?</w:tr>", tbl, re.S))
    body_rows = rows[1:]  # первая — заголовок
    target_rows = body_rows[-LAST_STEPS:]

    from PIL import Image

    w_px, h_px = Image.open(PNG).size
    cx = int(WIDTH_MM * EMU_MM)
    cy = int(cx * h_px / w_px)

    max_id = max(int(i) for i in re.findall(r'<wp:docPr id="(\d+)"', doc))

    new_tbl = tbl
    for row_m in reversed(target_rows):
        row = row_m.group(0)
        cells = list(re.finditer(r"<w:tc>.*?</w:tc>", row, re.S))
        sketch_cell = cells[1].group(0)

        # исходный абзац с эскизом берём как шаблон
        para = re.search(r"<w:p>.*?</w:p>", sketch_cell, re.S).group(0)
        # если рисунков уже два — пропускаем
        if len(re.findall(r"r:embed=", sketch_cell)) >= 2:
            continue

        max_id += 1
        # --- существующий эскиз: подгоняем ширину -----------------------
        ox, oy = (int(v) for v in re.search(
            r'<wp:extent cx="(\d+)" cy="(\d+)"/>', para).groups())
        first = para
        if CLEAR_FIRST:
            ncx = cx
            ncy = int(cx * oy / ox)
            first = re.sub(r'<wp:extent cx="\d+" cy="\d+"/>',
                           f'<wp:extent cx="{ncx}" cy="{ncy}"/>', first)
            first = re.sub(r'<a:ext cx="\d+" cy="\d+"/>',
                           f'<a:ext cx="{ncx}" cy="{ncy}"/>', first)

        # --- второй эскиз (вид сверху) ----------------------------------
        run = re.search(r"<w:r>.*?</w:r>", para, re.S).group(0)
        run2 = re.sub(r'r:embed="rId\d+"', f'r:embed="rId{new_id}"', run)
        run2 = re.sub(r'<wp:extent cx="\d+" cy="\d+"/>',
                      f'<wp:extent cx="{cx}" cy="{cy}"/>', run2)
        run2 = re.sub(r'<a:ext cx="\d+" cy="\d+"/>',
                      f'<a:ext cx="{cx}" cy="{cy}"/>', run2)
        run2 = re.sub(r'<wp:docPr id="\d+" name="[^"]*"',
                      f'<wp:docPr id="{max_id}" name="Изображения {max_id}"', run2)
        run2 = re.sub(r'descr="[^"]*"', f'descr="{DESCR}"', run2)

        first = first.replace("</w:p>", run2 + "</w:p>")
        new_cell = sketch_cell.replace(para, first)
        new_row = row.replace(sketch_cell, new_cell)
        new_tbl = new_tbl.replace(row, new_row, 1)

    doc = doc[:ti] + new_tbl + doc[tj:]
    data["word/document.xml"] = doc.encode("utf-8")

    tmp = "/tmp/out_tp_view.docx"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names + ([media_name] if media_name not in names else []):
            zout.writestr(n, data[n])
    shutil.move(tmp, DST)

    imgs = len(re.findall(r"r:embed=", new_tbl))
    print(f"новый rId{new_id} -> {media_name}, {WIDTH_MM} мм x {cy/EMU_MM:.1f} мм")
    print(f"рисунков в таблице: {imgs}")


if __name__ == "__main__":
    main()
