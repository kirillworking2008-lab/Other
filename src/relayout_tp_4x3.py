"""Пересборка раздела «3. Технологический процесс»: 4 листа по 3 операции.

- таблицы ТП (5 и 9 строк) разбиваются на 4 таблицы: операции 1-3, 4-6, 7-9, 10-12;
- каждая таблица начинается с новой страницы (pageBreakBefore);
- колонка «Эскиз» расширена, эскизы увеличены, строки фиксированной высоты;
- в штампах «Листов 27» -> «Листов 28»;
- в содержании (полный документ) 25/26/27 -> 26/27/28.
"""
import re
import shutil
import sys
import zipfile

EMU_CM = 360000

GRID = [680, 5200, 1450, 1150, 1442]          # 1,20 / 9,17 / 2,56 / 2,03 / 2,55 см
ROW_H = [3543]*3 + [3720]*3 + [3900]*3 + [2920, 4370, 4370]  # 6,25 / 6,56 / 6,88 / 5,15 + 7,7 + 7,7 см
IMG_BOX = [(8.8, 7.0)] * 7 + [(6.0, 6.6), (8.8, 7.0), (8.8, 5.0),
           (8.4, 3.4), (8.0, 4.0), (8.4, 3.4), (8.0, 4.0)]


SIG = re.compile(r'<w:gridCol w:w="680"\s*/><w:gridCol w:w="4649"\s*/>')


def set_row_format(row, widths, height=None):
    # ширины ячеек по порядку
    it = iter(widths)
    row = re.sub(r'<w:tcW w:w="\d+" w:type="dxa"\s*/>',
                 lambda m: '<w:tcW w:w="%d" w:type="dxa"/>' % next(it), row)
    if height:
        h = '<w:trHeight w:val="%d" w:hRule="atLeast"/>' % height
        if '<w:trPr>' in row:
            row = row.replace('<w:trPr>', '<w:trPr>' + h, 1)
        else:
            row = re.sub(r'(<w:tr[ >][^>]*>)', r'\1<w:trPr>' + h + '</w:trPr>', row, count=1)
    return row


def resize_inline(inline, cx, cy):
    inline = re.sub(r'(<wp:extent cx=")\d+(" cy=")\d+(")', r'\g<1>%d\g<2>%d\g<3>' % (cx, cy), inline, count=1)
    inline = re.sub(r'(<a:ext cx=")\d+(" cy=")\d+(")', r'\g<1>%d\g<2>%d\g<3>' % (cx, cy), inline, count=1)
    inline = re.sub(r'distL="\d+"', 'distL="0"', inline)
    inline = re.sub(r'distR="\d+"', 'distR="0"', inline)
    return inline


def build_tp(doc):
    tbls = [m for m in re.finditer(r'<w:tbl[ >].*?</w:tbl>', doc, re.S)]
    tp = [m for m in tbls if SIG.search(m.group(0))]
    assert len(tp) == 2, "не найдены таблицы ТП: %d" % len(tp)
    ta, tb = tp[0].group(0), tp[1].group(0)

    rows_a = re.findall(r'<w:tr[ >].*?</w:tr>', ta, re.S)
    rows_b = re.findall(r'<w:tr[ >].*?</w:tr>', tb, re.S)
    header = rows_a[0]
    ops = rows_a[1:] + rows_b[1:]
    assert len(ops) == 12, len(ops)

    # оформление строк
    header = set_row_format(header, GRID)
    ops = [set_row_format(r, GRID, h) for r, h in zip(ops, ROW_H)]

    # отступы картинок + размеры
    grid_xml = ''.join('<w:gridCol w:w="%d"/>' % w for w in GRID)
    counter = {'i': 0}

    def fix_images(text):
        def repl(m):
            i = counter['i']
            counter['i'] += 1
            inline = m.group(0)
            ext = re.search(r'<wp:extent cx="(\d+)" cy="(\d+)"', inline)
            ox, oy = int(ext.group(1)), int(ext.group(2))
            aspect = oy / ox
            mw, mh = IMG_BOX[i] if i < len(IMG_BOX) else (9.2, 7.0)
            w_cm = min(mw, mh / aspect)
            h_cm = w_cm * aspect
            return resize_inline(inline, int(w_cm * EMU_CM), int(h_cm * EMU_CM))
        return re.sub(r'<wp:inline.*?</wp:inline>', repl, text, flags=re.S)

    tables = []
    for page in range(4):
        part = [header] + ops[page * 3: page * 3 + 3]
        body = fix_images(''.join(part))
        first_row = re.search(r'<w:tr[ >]', ta).start()
        prefix = ta[:first_row]
        prefix = prefix.replace('<w:tblW w:w="0" w:type="auto" />',
                                '<w:tblW w:w="9922" w:type="dxa" />')
        prefix = prefix.replace('<w:tblW w:w="0" w:type="auto"/>',
                                '<w:tblW w:w="9922" w:type="dxa"/>')
        prefix = re.sub(r'<w:tblGrid>.*?</w:tblGrid>',
                        '<w:tblGrid>' + grid_xml + '</w:tblGrid>', prefix, count=1, flags=re.S)
        tbl = prefix + body + '</w:tbl>'
        tables.append(tbl)

    break_p = ('<w:p><w:pPr><w:pageBreakBefore/><w:spacing w:before="0" w:after="0" '
               'w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>')

    new_region = tables[0] + break_p + tables[1] + break_p + tables[2] + break_p + tables[3]

    start, end = tp[0].start(), tp[1].end()
    between = doc[tp[0].end():tp[1].start()]          # абзац с разрывом секции
    new_region = (tables[0] + between + break_p.join(tables[1:]))
    doc = doc[:start] + new_region + doc[end:]
    return doc, counter['i']


def patch(path_in, path_out, full_doc=False):
    zin = zipfile.ZipFile(path_in)
    parts = {n: zin.read(n) for n in zin.namelist()}
    zin.close()

    doc = parts['word/document.xml'].decode()
    doc, nimg = build_tp(doc)
    print("  эскизов обработано:", nimg)
    parts['word/document.xml'] = doc.encode()

    # «Листов 27» -> 28 во всех колонтитулах
    for n in list(parts):
        if n.startswith('word/header') and n.endswith('.xml'):
            x = parts[n].decode()
            if '<w:t>27</w:t>' in x:
                y = x.replace('<w:t>27</w:t>', '<w:t>28</w:t>')
                parts[n] = y.encode()
                print("  штамп:", n, "27 -> 28")

    if full_doc:
        d = parts['word/document.xml'].decode()
        reps = [('4. Техника безопасности', 25, 26),
                ('Заключение', 26, 27),
                ('Список литературы', 27, 28)]
        for label, old, new in reps:
            pat = re.compile(r'(<w:t>' + re.escape(label) + r'</w:t>.{0,400}?<w:tab\s*/>\s*<w:t>)'
                             + str(old) + r'(</w:t>)', re.S)
            d, k = pat.subn(r'\g<1>%d\g<2>' % new, d, count=1)
            print("  содержание:", label, old, "->", new, "ok" if k else "НЕ НАЙДЕНО")
        parts['word/document.xml'] = d.encode()

    zout = zipfile.ZipFile(path_out, 'w', zipfile.ZIP_DEFLATED)
    for item in zipfile.ZipFile(path_in).infolist():
        zout.writestr(item, parts[item.filename])
    zout.close()
    print("  ->", path_out)


if __name__ == '__main__':
    print("выдержка:")
    patch('УП 04 — Технологический процесс (листы 22-25).docx',
          '/tmp/tp_new_excerpt.docx')
    print("полный документ:")
    patch('УП 04 ЗАВОДОВСКАЯ ФИНАЛ.docx', '/tmp/tp_new_full.docx', full_doc=True)
