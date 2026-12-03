# -*- coding: utf-8 -*-
"""Добавляет раздел «4. Техника безопасности» перед заключением,
обновляет содержание и число листов в штампах."""
import re
import shutil
import zipfile

SRC = "Отчёт по УП.04 Клячин-Запорная скоба.docx"

SECT_FULL = ('<w:sectPr><w:headerReference w:type="default" r:id="rId9"/>'
             '<w:pgSz w:w="11906" w:h="16838"/>'
             '<w:pgMar w:top="680" w:right="567" w:bottom="2835" w:left="1417" '
             'w:header="340" w:footer="709" w:gutter="0"/>'
             '<w:cols w:space="708"/><w:docGrid w:linePitch="360"/></w:sectPr>')

HEAD_PPR = ('<w:pPr><w:pageBreakBefore/>'
            '<w:spacing w:before="120" w:after="120" w:line="360" w:lineRule="auto"/>'
            '<w:jc w:val="center"/>{sect}</w:pPr>')
BODY_PPR = ('<w:pPr><w:spacing w:line="360" w:lineRule="auto"/>'
            '<w:ind w:firstLine="709"/><w:jc w:val="both"/>{sect}</w:pPr>')

PARAS = [
    "Работы по изготовлению скобы выполняют в спецодежде и защитных очках. "
    "Рукава застёгивают, волосы убирают под головной убор: вращающийся патрон "
    "сверлильного станка легко захватывает свисающую одежду.",

    "Перед началом работы проверяют исправность инструмента и оборудования: "
    "у молотка и киянки — крепление головки на рукоятке, у ножниц — состояние "
    "лезвий и шарнира, у тисков — плавность хода винта, у станка — заземление, "
    "ограждение патрона и работу пусковой кнопки. Инструмент с трещинами, "
    "сколами и расшатанной рукояткой к работе не допускают.",

    "Заготовку режут ножницами только по разметке, придерживая отрезаемую часть "
    "так, чтобы пальцы оставались не ближе 10 мм от линии реза. При гибке "
    "заготовку надёжно зажимают в тисках, а удары киянкой наносят по детали, "
    "а не по губкам тисков.",

    "При сверлении деталь крепят в тисках или струбцине, сверло подводят к "
    "накерненному центру плавно, без рывка; стружку удаляют крючком или щёткой, "
    "а не руками и не струёй воздуха.",

    "По окончании работы убирают стружку, очищают и смазывают инструмент, "
    "приводят в порядок рабочее место, а промасленную ветошь складывают в "
    "металлическую тару. О замеченных неисправностях сообщают руководителю "
    "практики.",
]


def para(text, ppr_tpl, sect=""):
    return (f'<w:p>{ppr_tpl.format(sect=sect)}'
            f'<w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t xml:space="preserve">{text}</w:t></w:r></w:p>')


def main():
    zin = zipfile.ZipFile(SRC)
    names = zin.namelist()
    data = {n: zin.read(n) for n in names}
    zin.close()

    doc = data["word/document.xml"].decode("utf-8")

    # --- 1. блок «4. Техника безопасности» ---------------------------------
    # последнее вхождение — заголовок раздела (первое — строка содержания)
    k = doc.rfind("<w:t>Заключение</w:t>")
    p0 = doc.rfind("<w:p ", 0, k)

    head = para("4. Техника безопасности", HEAD_PPR)
    body = "".join(para(t, BODY_PPR) for t in PARAS[:-1])
    body += para(PARAS[-1], BODY_PPR, SECT_FULL)

    doc = doc[:p0] + head + body + doc[p0:]

    # --- 2. содержание ------------------------------------------------------
    new_row = ('<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9865"/></w:tabs>'
               '<w:spacing w:line="360" w:lineRule="auto"/></w:pPr>'
               '<w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t>4. Техника безопасности</w:t></w:r>'
               '<w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:tab/><w:t>25</w:t></w:r></w:p>')
    anchor = '<w:t>3. Технологический процесс</w:t>'
    a = doc.find(anchor)
    e = doc.find("</w:p>", a) + len("</w:p>")
    doc = doc[:e] + new_row + doc[e:]

    # номера страниц в содержании: Заключение 25->26, Список литературы 26->27
    doc = doc.replace('<w:t>Заключение</w:t></w:r><w:r><w:rPr><w:sz w:val="28"/></w:rPr>'
                      '<w:tab/><w:t>25</w:t>',
                      '<w:t>Заключение</w:t></w:r><w:r><w:rPr><w:sz w:val="28"/></w:rPr>'
                      '<w:tab/><w:t>26</w:t>')
    doc = doc.replace('<w:t>Список литературы</w:t></w:r><w:r><w:rPr><w:sz w:val="28"/></w:rPr>'
                      '<w:tab/><w:t>26</w:t>',
                      '<w:t>Список литературы</w:t></w:r><w:r><w:rPr><w:sz w:val="28"/></w:rPr>'
                      '<w:tab/><w:t>27</w:t>')
    data["word/document.xml"] = doc.encode("utf-8")

    # --- 3. «Листов 26» -> «Листов 27» в штампах ---------------------------
    for hf in ("word/header1.xml", "word/header2.xml"):
        h = data[hf].decode("utf-8")
        n = h.count("<w:t>26</w:t>")
        h = h.replace("<w:t>26</w:t>", "<w:t>27</w:t>")
        data[hf] = h.encode("utf-8")
        print(hf, "заменено 26->27:", n)

    with zipfile.ZipFile("/tmp/tb.docx", "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, data[n])
    shutil.move("/tmp/tb.docx", SRC)
    print("готово")


if __name__ == "__main__":
    main()
