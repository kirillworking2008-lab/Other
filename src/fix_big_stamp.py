# -*- coding: utf-8 -*-
"""Правка большого штампа (header1):
  - в графе «Лист» статичная цифра заменяется полем PAGE;
  - текст «Изм.» и «Подпись» пересобирается одним run (в исходнике он разбит
    на части и не отображается).
"""
import re
import shutil
import zipfile

SRC = "Отчёт по УП.04 Клячин-Запорная скоба.docx"

FIELD_PAGE = ('<w:fldChar w:fldCharType="begin"/></w:r>'
              '<w:r><w:rPr><w:sz w:val="18"/><w:lang w:val="ru-RU"/></w:rPr>'
              '<w:instrText xml:space="preserve"> PAGE \\* MERGEFORMAT </w:instrText></w:r>'
              '<w:r><w:rPr><w:sz w:val="18"/><w:lang w:val="ru-RU"/></w:rPr>'
              '<w:fldChar w:fldCharType="separate"/></w:r>'
              '<w:r><w:rPr><w:sz w:val="18"/><w:lang w:val="ru-RU"/></w:rPr>'
              '<w:t>2</w:t></w:r>'
              '<w:r><w:rPr><w:sz w:val="18"/><w:lang w:val="ru-RU"/></w:rPr>'
              '<w:fldChar w:fldCharType="end"/></w:r><w:r><w:rPr>'
              '<w:sz w:val="18"/><w:lang w:val="ru-RU"/></w:rPr>')

RPR = ('<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
       '<w:i w:val="0"/><w:sz w:val="18"/><w:lang w:val="ru-RU"/></w:rPr>')


def rebuild_para(xml, marker, text):
    """Заменяет абзац, содержащий <w:t>marker</w:t>, на один run с text."""
    out = xml
    n = 0
    while True:
        i = out.find(f"<w:t>{marker}</w:t>")
        if i < 0:
            break
        p0 = out.rfind("<w:p ", 0, i)
        p1 = out.find("</w:p>", i)
        if p0 < 0 or p1 < 0:
            break
        p1 += len("</w:p>")
        p = out[p0:p1]
        ppr = re.search(r"<w:pPr>.*?</w:pPr>", p, re.S)
        ppr = ppr.group(0) if ppr else ""
        head = re.match(r"<w:p\b[^>]*>", p).group(0)
        new = head + ppr + f"<w:r>{RPR}<w:t>{text}</w:t></w:r></w:p>"
        out = out[:p0] + new + out[p1:]
        n += 1
        if n > 20:
            break
    return out, n


def main():
    zin = zipfile.ZipFile(SRC)
    names = zin.namelist()
    data = {n: zin.read(n) for n in names}
    zin.close()

    h = data["word/header1.xml"].decode("utf-8")

    # 1) «Изм.» и «Подпись» — одним run
    h, n1 = rebuild_para(h, "Изм", "Изм.")
    h, n2 = rebuild_para(h, "Подпись", "Подпись")

    # 2) статичная «2» в графе «Лист» -> поле PAGE (обе копии: DrawingML и VML)
    old = ('<w:r><w:rPr><w:sz w:val="18"/><w:lang w:val="ru-RU"/></w:rPr>'
           '<w:t>2</w:t></w:r>')
    n3 = h.count(old)
    h = h.replace(old, FIELD_PAGE + '<w:t>2</w:t></w:r>')

    data["word/header1.xml"] = h.encode("utf-8")

    with zipfile.ZipFile("/tmp/h1.docx", "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, data[n])
    shutil.move("/tmp/h1.docx", SRC)
    print(f"Изм.: {n1}, Подпись: {n2}, поле PAGE вместо '2': {n3}")


if __name__ == "__main__":
    main()
