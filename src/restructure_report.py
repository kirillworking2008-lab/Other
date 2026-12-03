# -*- coding: utf-8 -*-
"""Реструктуризация отчёта УП.04:
  1) подпункты 1.1-1.5 (оборудование) и 2.1-2.11 (инструменты) в заголовках и в содержании;
  2) полный штамп (форма 2) на первой странице каждой главы:
     Содержание, Введение, 1 Оборудование, 2 Инструменты, 3 ТП, Заключение, Список литературы;
  3) таблица ТП делится, чтобы продолжение шло уже с малым штампом.
Остальное содержимое не меняется.
"""
import re
import shutil
import zipfile

SRC = "Отчёт по УП.04 Клячин-Запорная скоба.docx"
DST = "Отчёт по УП.04 Клячин-Запорная скоба.docx"

SECT_FULL = ('<w:sectPr><w:headerReference w:type="default" r:id="rId9"/>'
             '<w:pgSz w:w="11906" w:h="16838"/>'
             '<w:pgMar w:top="680" w:right="567" w:bottom="2835" w:left="1417" '
             'w:header="340" w:footer="709" w:gutter="0"/>'
             '<w:cols w:space="708"/><w:docGrid w:linePitch="360"/></w:sectPr>')
SECT_SMALL = SECT_FULL.replace('r:id="rId9"', 'r:id="rId26"')

EQUIP = [("Слесарный верстак", 5), ("Слесарные тиски", 6),
         ("Разметочная плита", 7), ("Сверлильный станок", 8),
         ("Поверочная плита", 9)]
TOOLS = [("Ножницы по металлу", 11), ("Штангенциркуль", 12), ("Чертилка", 13),
         ("Угольник", 14), ("Кернер", 15), ("Слесарный молоток", 16),
         ("Сверло Ø3,1 мм", 17), ("Киянка", 18), ("Оправка", 19),
         ("Напильник", 20), ("Шлифовальная шкурка", 21)]

TOC_ROW = ('<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9865"/></w:tabs>'
           '<w:spacing w:line="360" w:lineRule="auto"/><w:ind w:left="567"/></w:pPr>'
           '<w:r><w:rPr><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>'
           '<w:t>{title}</w:t></w:r>'
           '<w:r><w:rPr><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>'
           '<w:tab/><w:t>{page}</w:t></w:r></w:p>')


def add_sectpr(para_xml, sect):
    """Вставляет sectPr в конец pPr абзаца."""
    if "<w:pPr>" in para_xml:
        i = para_xml.rfind("</w:pPr>")
        return para_xml[:i] + sect + para_xml[i:]
    m = re.match(r"<w:p\b[^>]*>", para_xml)
    return para_xml[:m.end()] + "<w:pPr>" + sect + "</w:pPr>" + para_xml[m.end():]


def para_text(p):
    return "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))


def set_para_text(p, text):
    """Заменяет весь текст абзаца, сохраняя форматирование первого run."""
    runs = list(re.finditer(r"<w:r\b[^>]*>.*?</w:r>", p, re.S))
    if not runs:
        return p
    first = runs[0].group(0)
    new_first = re.sub(r"<w:t[^>]*>[^<]*</w:t>", "", first)
    new_first = new_first.replace("</w:r>", f"<w:t>{text}</w:t></w:r>")
    if "<w:t>" not in new_first:
        new_first = new_first.replace("</w:r>", f"<w:t>{text}</w:t></w:r>")
    out = p
    for m in reversed(runs):
        repl = new_first if m.start() == runs[0].start() else ""
        out = out[:m.start()] + repl + out[m.end():]
    return out


def main():
    zin = zipfile.ZipFile(SRC)
    names = zin.namelist()
    data = {n: zin.read(n) for n in names}
    zin.close()

    doc = data["word/document.xml"].decode("utf-8")
    b0 = doc.find("<w:body>") + len("<w:body>")
    b1 = doc.rfind("</w:body>")
    body = doc[b0:b1]

    paras = list(re.finditer(r"<w:p\b[^>]*>.*?</w:p>", body, re.S))
    texts = [para_text(m.group(0)).strip() for m in paras]
    idx = {}
    for i, t in enumerate(texts):
        idx.setdefault(t, i)

    # ---------- 1. нумерация подзаголовков -------------------------------
    edits = []  # (start, end, new_xml)
    for n, (title, page) in enumerate(EQUIP, start=1):
        i = idx[title]
        p = paras[i].group(0)
        edits.append((paras[i].start(), paras[i].end(),
                      set_para_text(p, f"1.{n} {title}")))
    for n, (title, page) in enumerate(TOOLS, start=1):
        i = idx[title]
        p = paras[i].group(0)
        edits.append((paras[i].start(), paras[i].end(),
                      set_para_text(p, f"2.{n} {title}")))

    # ---------- 2. содержание с подпунктами -------------------------------
    def toc_rows(items, prefix):
        return "".join(TOC_ROW.format(title=f"{prefix}{n} {t}", page=p)
                       for n, (t, p) in enumerate(items, start=1))

    i_eq = idx["1. Оборудование4"]
    i_tl = idx["2. Инструменты10"]
    edits.append((paras[i_eq].end(), paras[i_eq].end(), toc_rows(EQUIP, "1.")))
    edits.append((paras[i_tl].end(), paras[i_tl].end(), toc_rows(TOOLS, "2.")))

    for s, e, new in sorted(edits, reverse=True):
        body = body[:s] + new + body[e:]

    # ---------- 3. секции с полным штампом --------------------------------
    paras = list(re.finditer(r"<w:p\b[^>]*>.*?</w:p>", body, re.S))
    texts = [para_text(m.group(0)).strip() for m in paras]

    def find(txt):
        for i, t in enumerate(texts):
            if t == txt:
                return i
        raise KeyError(txt)

    # абзац, которым заканчивается секция (последний перед новой главой)
    last_intro = find("Объектом рассмотрения является запорная скоба, предметом — "
                      "технология её изготовления слесарным способом.")

    marks = []  # (номер абзаца, sectPr) — sectPr задаёт свойства секции, кончающейся этим абзацем
    marks.append((last_intro, SECT_FULL))                  # Введение
    marks.append((find("По каждому виду оборудования отведён отдельный лист: "
                       "назначение, устройство, приёмы работы и уход."),
                  SECT_FULL))                              # 1. Оборудование
    marks.append((find("Рисунок 5 – Поверочная плита"), SECT_SMALL))   # 1.1-1.5
    marks.append((find("Каждый инструмент описан на отдельном листе с указанием "
                       "назначения, устройства и приёмов работы."),
                  SECT_FULL))                              # 2. Инструменты
    marks.append((find("Рисунок 16 – Шлифовальная шкурка"), SECT_SMALL))  # 2.1-2.11
    i_conc = find("Заключение")
    marks.append((i_conc - 1, SECT_SMALL))                 # ТП (продолжение таблицы)
    i_lit = find("Список литературы")
    marks.append((i_lit - 1, SECT_FULL))                   # Заключение

    for i, sect in reversed(marks):
        m = paras[i]
        body = body[:m.start()] + add_sectpr(m.group(0), sect) + body[m.end():]

    # ---------- 4. таблица ТП: первая часть на листе с полным штампом -------
    m_tbl = re.search(r"<w:tbl\b.*?</w:tbl>", body, re.S)
    tbl = m_tbl.group(0)
    rows = list(re.finditer(r"<w:tr\b.*?</w:tr>", tbl, re.S))
    SPLIT = 6                      # шапка + операции 1-5
    head = tbl[:rows[0].start()]
    body1 = "".join(m.group(0) for m in rows[:SPLIT])
    body2 = "".join(m.group(0) for m in rows[SPLIT:])
    sep = ('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" '
           'w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/>'
           '</w:rPr>' + SECT_FULL + '</w:pPr>'
           '<w:r><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:r></w:p>')
    new_tbl = (head + body1 + "</w:tbl>" + sep
               + head + rows[0].group(0) + body2 + "</w:tbl>")
    body = body[:m_tbl.start()] + new_tbl + body[m_tbl.end():]

    doc = doc[:b0] + body + doc[b1:]

    # ---------- 5. список литературы — с полным штампом --------------------
    k = doc.rfind("<w:sectPr")
    doc = doc[:k] + doc[k:].replace('r:id="rId26"', 'r:id="rId9"', 1)

    data["word/document.xml"] = doc.encode("utf-8")

    tmp = "/tmp/restruct.docx"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, data[n])
    shutil.move(tmp, DST)
    print("готово")


if __name__ == "__main__":
    main()
