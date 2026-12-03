# -*- coding: utf-8 -*-
"""Вставка технологического процесса (таблица переходов) в отчёт УП.04.

Берёт отчёт «УП 04.docx» (отредактированный пользователем: титул УП.04,
период 30.11–05.12.2026, руководитель Заводовская В.В.), подставляет
таблицу из «ТП слес_A4_книжная.docx» на страницу раздела
«3. Технологический процесс» и подгоняет её под поле отчёта:
ширины столбцов, шрифт 9 пт, кант-сплит строк, перенос 12 эскизов.

Полученная таблица остаётся в секции тела, поэтому рамка и штамп
(колонтитулы) применяются к ней автоматически; сквозная нумерация
листов идёт полем PAGE, число листов в штампе правится отдельно.
"""
import copy
import re
import shutil
import zipfile

from docx import Document
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT

SRC = "google_drive/УП 04.docx"
TP = "google_drive/ТП слес_A4_книжная.docx"
OUT = "Отчёт по УП.04 Клячин-Запорная скоба.docx"

COL_W = [794, 3626, 2281, 1611, 1607]   # twips, сумма 9919 = 175 мм
TOC_PAGES = {"Заключение": "25", "Список литературы": "26"}
SHEETS = "26"


def build():
    src = Document(SRC)
    tp = Document(TP)
    tbl = copy.deepcopy(tp.tables[0]._tbl)

    # изображения: переносим части и подменяем rId
    mapping = {}
    for el in tbl.iter():
        rid = el.get(qn("r:embed")) or el.get(qn("r:id"))
        if not rid or rid in mapping:
            continue
        part = tp.part.related_parts[rid]
        if part.content_type.startswith("image/"):
            mapping[rid] = src.part.relate_to(part, RT.IMAGE)
    for el in tbl.iter():
        for attr in (qn("r:embed"), qn("r:id")):
            rid = el.get(attr)
            if rid and rid in mapping:
                el.set(attr, mapping[rid])

    # ширины столбцов под поле отчёта
    for tr in tbl.findall(qn("w:tr")):
        for i, tc in enumerate(tr.findall(qn("w:tc"))):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = tc.makeelement(qn("w:tcPr"), {})
                tc.insert(0, tcPr)
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = tcPr.makeelement(qn("w:tcW"), {})
                tcPr.insert(0, tcW)
            tcW.set(qn("w:w"), str(COL_W[i]))
            tcW.set(qn("w:type"), "dxa")
    grid = tbl.find(qn("w:tblGrid"))
    for gc, w in zip(grid.findall(qn("w:gridCol")), COL_W):
        gc.set(qn("w:w"), str(w))

    # эскизы масштабируем вместе со столбцом
    k = COL_W[1] / 3982.0
    for el in tbl.iter():
        if el.tag in (qn("wp:extent"), qn("a:ext")):
            for a in ("cx", "cy"):
                v = el.get(a)
                if v and v.isdigit():
                    el.set(a, str(int(int(v) * k)))

    # шрифт таблицы 9 пт
    for r in tbl.iter(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            rPr = r.makeelement(qn("w:rPr"), {})
            r.insert(0, rPr)
        for tag in ("w:sz", "w:szCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = rPr.makeelement(qn(tag), {})
                rPr.append(el)
            el.set(qn("w:val"), "18")

    # строки не разрываются между листами
    for tr in tbl.findall(qn("w:tr")):
        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = tr.makeelement(qn("w:trPr"), {})
            tr.insert(0, trPr)
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(trPr.makeelement(qn("w:cantSplit"), {}))

    anchor = None
    for p in src.paragraphs:
        pb = p._p.pPr is not None and p._p.pPr.find(qn("w:pageBreakBefore")) is not None
        if p.text.strip() == "3. Технологический процесс" and pb:
            anchor = p
            break
    assert anchor is not None, "заголовок раздела 3 не найден"
    anchor._p.addnext(tbl)

    # номера страниц в содержании
    for p in src.paragraphs:
        text = p.text
        if "\t" not in text:
            continue
        for key, page in TOC_PAGES.items():
            if text.startswith(key):
                runs = p.runs
                runs[0].text = key
                runs[1].text = "\t" + page

    src.save(OUT)
    fix_sheets(OUT)
    print("готово:", OUT)


def fix_sheets(path):
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in ("word/header1.xml", "word/header2.xml"):
                text = data.decode("utf-8").replace("<w:t>24</w:t>", f"<w:t>{SHEETS}</w:t>")
                data = text.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, path)


if __name__ == "__main__":
    build()
