# -*- coding: utf-8 -*-
"""Замена эскизов в таблице ТП отчёта УП.04.

Берёт отчёт «УП 04 (с ТП, готовый).docx», ничего не меняет, кроме картинок
в столбце «Эскиз», и подставляет эскизы из файла пользователя
«Технологический_процесс_изготовления_детали.docx» — по номеру операции.
"""
import io

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Mm
from docx.opc.part import Part
from docx.opc.packuri import PackURI
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from PIL import Image

SRC = "google_drive/УП 04 (с ТП, готовый).docx"
NEW = "google_drive/Технологический_процесс_изготовления_детали.docx"
OUT = "Отчёт по УП.04 Клячин-Запорная скоба.docx"

FIG_WIDTH_MM = 56.0


def op_images(doc):
    """{номер операции: (blob, content_type, расширение)} по таблице нового ТП."""
    data = {}
    for row in doc.tables[0].rows[1:]:
        num = row.cells[0].text.strip()
        blip = row.cells[1]._tc.find('.//' + qn('a:blip'))
        if not num.isdigit() or blip is None:
            continue
        part = doc.part.related_parts[blip.get(qn('r:embed'))]
        ext = ".png" if "png" in part.content_type else ".jpeg"
        data[int(num)] = (part.blob, part.content_type, ext)
    return data


def main():
    doc = Document(SRC)
    images = op_images(Document(NEW))
    print("эскизов в новом ТП:", len(images))

    media = [p for p in doc.part.package.iter_parts()
             if str(p.partname).startswith("/word/media/")]
    n = len(media)

    replaced = 0
    for row in doc.tables[0].rows[1:]:
        num = row.cells[0].text.strip()
        if not num.isdigit() or int(num) not in images:
            continue
        blob, ctype, ext = images[int(num)]
        cell = row.cells[1]._tc

        n += 1
        ipart = Part(PackURI(f"/word/media/tp_new_{n}{ext}"), ctype, blob,
                     doc.part.package)
        rid = doc.part.relate_to(ipart, RT.IMAGE)

        for el in cell.iter(qn('a:blip')):
            if el.get(qn('r:embed')):
                el.set(qn('r:embed'), rid)
        for el in cell.iter('{urn:schemas-microsoft-com:vml}imagedata'):
            if el.get(qn('r:id')):
                el.set(qn('r:id'), rid)

        im = Image.open(io.BytesIO(blob))
        cx = int(Mm(FIG_WIDTH_MM))
        cy = int(cx * im.height / im.width)
        for tag in ('wp:extent', 'a:ext'):
            for el in cell.iter(qn(tag)):
                el.set('cx', str(cx))
                el.set('cy', str(cy))
        replaced += 1

    print("заменено эскизов:", replaced)
    doc.save(OUT)
    print("сохранено:", OUT)


if __name__ == "__main__":
    main()
