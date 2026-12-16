"""
Таблиці фінансової звітності у вигляді, близькому до бланків форм № 1 і № 2.
Одна таблиця = один звітний рік: шапка (підприємство, коди), Баланс і Звіт про фінансові результати.

Модуль лише малює таблиці в документі Word (python-docx). Звідки брати числа, вирішує
той, хто його викликає: step5_appendix.py бере їх з data/1_extracted (оригінальні звіти).

Формат даних одного року (dict):
    year      звітний рік, напр. 2025
    header    {"name", "edrpou", "terr", "katottg", "opf", "kopfg", "kved", "kvednm", "address"}
    f1        {код: (на початок, на кінець)}       — значення в тис. грн, None = немає даних
    f2        {код: (звітний рік, попередній рік)}
    source    текст рядка «Джерело: …» під таблицею
    note      примітка (необов'язково)
"""
from copy import deepcopy

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm

FONT = "Times New Roman"
SIZE = 8
LINE = 8.5

# Розділи бланків: (код, з якого починається розділ, назва розділу)
F1_SECTIONS = [
    (1000, 1400, "АКТИВ"), (1000, 1100, "I. Необоротні активи"), (1100, 1200, "II. Оборотні активи"),
    (1200, 1300, "III. Необоротні активи, утримувані для продажу, та групи вибуття"),
    (1400, 2000, "ПАСИВ"), (1400, 1500, "I. Власний капітал"),
    (1500, 1600, "II. Довгострокові зобов’язання і забезпечення"),
    (1600, 1700, "III. Поточні зобов’язання і забезпечення"),
    (1700, 1800, "IV. Зобов’язання, пов’язані з необоротними активами, утримуваними для продажу"),
]
F2_SECTIONS = [(2000, 2400, "I. Фінансові результати"), (2400, 2500, "II. Сукупний дохід"),
               (2500, 2600, "III. Елементи операційних витрат")]
TOTALS = {"1095", "1195", "1300", "1495", "1595", "1695", "1900", "2090", "2190", "2290", "2350", "2465", "2550"}
# Статті витрат у формі № 2 подаються в дужках
F2_EXPENSES = {"2050", "2095", "2130", "2150", "2180", "2195", "2250", "2255", "2270", "2295", "2355"}

W = [Cm(11.1), Cm(1.2), Cm(2.6), Cm(2.6)]   # ширина колонок; разом ≈ ширина тексту на сторінці


def fmt(v, expense=False):
    if v is None:
        return "н/д"
    v = round(float(v))
    if v == 0:
        return "–"
    s = f"{abs(v):,}".replace(",", "\u00a0")
    if expense or v < 0:
        return f"({s})"
    return s


def _cell_text(cell, text, bold=False, align="left", italic=False):
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = Pt(LINE)
    p.paragraph_format.first_line_indent = Cm(0)
    p.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                   "right": WD_ALIGN_PARAGRAPH.RIGHT}[align]
    r = p.add_run(text)
    r.font.name = FONT
    r.font.size = Pt(SIZE)
    r.font.bold = bold
    r.font.italic = italic
    r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)


def _borders(table):
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(old)
    b = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "000000")
        b.append(e)
    look = tblPr.find(qn("w:tblLook"))
    add = (lambda e: look.addprevious(e)) if look is not None else tblPr.append
    add(b)
    mar = OxmlElement("w:tblCellMar")
    for side, w in (("top", 0), ("left", 57), ("bottom", 0), ("right", 57)):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:w"), str(w))
        e.set(qn("w:type"), "dxa")
        mar.append(e)
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    add(lay)
    add(mar)


def _repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    e = OxmlElement("w:tblHeader")
    trPr.append(e)


def _no_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def _new_table(doc):
    t = doc.add_table(rows=0, cols=4)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    _borders(t)
    for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), W):
        gc.set(qn("w:w"), str(int(w.twips)))
    return t


def _row(t, texts, bold=False, merge=None, aligns=None, italic=False):
    row = t.add_row()
    _no_split(row)
    for i, w in enumerate(W):
        row.cells[i].width = w
    if merge:                               # (from, to) — об'єднати клітинки
        a, b = merge
        m = row.cells[a].merge(row.cells[b])
        for extra in m.paragraphs[1:]:
            extra._element.getparent().remove(extra._element)
    aligns = aligns or ["left", "center", "right", "right"]
    skip = set(range(merge[0] + 1, merge[1] + 1)) if merge else set()
    for i, text in enumerate(texts):
        if i in skip:
            continue
        _cell_text(row.cells[i], text, bold=bold, align=aligns[i], italic=italic)
    return row


def _header_block(t, year, h, *_):
    pairs = [
        (f"Підприємство: {h['name']}", f"за ЄДРПОУ: {h['edrpou']}"),
        (f"Територія: {h['terr']}", f"за КАТОТТГ: {h['katottg']}"),
        (f"Організаційно-правова форма господарювання: {h['opf']}", f"за КОПФГ: {h['kopfg']}"),
        (f"Вид економічної діяльності: {h['kvednm']}", f"за КВЕД: {h['kved']}"),
    ]
    for left, right in pairs:
        row = t.add_row()
        _no_split(row)
        for i, w in enumerate(W):
            row.cells[i].width = w
        a = row.cells[0].merge(row.cells[1])
        b = row.cells[2].merge(row.cells[3])
        for c, text in ((a, left), (b, right)):
            for extra in c.paragraphs[1:]:
                extra._element.getparent().remove(extra._element)
            _cell_text(c, text, align="left")
    _row(t, [f"Адреса: {h['address']}", "", "", ""], merge=(0, 3))


def _form_part(t, title, code_ddkud, cols, rows, sections, names, expenses=frozenset(), numbering=True):
    _row(t, [f"{title}   Форма № {code_ddkud[0]}, код за ДКУД {code_ddkud[1]}", "", "", ""],
         bold=True, merge=(0, 3), aligns=["center"] * 4)
    hr = _row(t, ["Стаття", "Код рядка", cols[0], cols[1]], bold=True, aligns=["center"] * 4)
    _repeat_header(hr)
    if numbering:
        _row(t, ["1", "2", "3", "4"], aligns=["center"] * 4)
    printed = set()
    for code in sorted(rows, key=int):
        for start, end, name in sections:
            if name not in printed and start <= int(code) < end:
                _row(t, [name, "", "", ""], bold=True, merge=(0, 3), aligns=["center"] * 4)
                printed.add(name)
        a, b = rows[code]
        exp = code in expenses
        _row(t, [names.get(code, code).strip(), code, fmt(a, exp), fmt(b, exp)], bold=code in TOTALS)


# Компактний варіант (одна сторінка на рік): без рядків «у т.ч.», первісної вартості і зносу,
# без розділів II–III форми № 2 (сукупний дохід дублює чистий прибуток, елементи витрат довідкові)
COMPACT_F1_SECTIONS = [s for s in F1_SECTIONS if s[2] not in ("АКТИВ", "ПАСИВ")]
COMPACT_F2_SECTIONS = []


def add_year_table(doc, data, names, label="Таблиця А.1", compact=True):
    """Додає в кінець doc один рік: підпис, назву, шапку, Баланс і Звіт про фінансові результати.
    compact=True — усе на одній сторінці; compact=False — повні форми, Ф2 на окремій сторінці."""
    y = data["year"]

    def para(text, align, bold=False, size=14, page_break=False):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.page_break_before = page_break
        r = p.add_run(text)
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        return p

    def keep(code, form):
        if not compact:
            return True
        if names.get(code, "").startswith(" ") or code in ("1011", "1012"):
            return False
        return not (form == 2 and int(code) >= 2400)

    para(label, WD_ALIGN_PARAGRAPH.RIGHT)
    para(f"Фінансова звітність ТОВ «ОККО-ДРАЙВ» за {y} р., тис. грн", WD_ALIGN_PARAGRAPH.CENTER, bold=True)
    t = _new_table(doc)
    _header_block(t, y, data["header"], None, None, None, None)
    f1 = {k: v for k, v in data["f1"].items() if any(x not in (None, 0) for x in v) and keep(k, 1)}
    f2 = {k: v for k, v in data["f2"].items() if any(x not in (None, 0) for x in v) and keep(k, 2)}
    _form_part(t, f"Баланс (Звіт про фінансовий стан) на 31.12.{y} р.", ("1", "1801001"),
               ("На початок звітного періоду", "На кінець звітного періоду"), f1,
               COMPACT_F1_SECTIONS if compact else F1_SECTIONS, names, numbering=not compact)
    if compact:
        t2 = t
    else:
        para("Продовження табл. " + label.split()[-1], WD_ALIGN_PARAGRAPH.RIGHT, page_break=True)
        t2 = _new_table(doc)
    _form_part(t2, f"Звіт про фінансові результати (Звіт про сукупний дохід) за {y} р.", ("2", "1801003"),
               ("За звітний період", "За аналогічний період попереднього року"), f2,
               COMPACT_F2_SECTIONS if compact else F2_SECTIONS, names,
               expenses=F2_EXPENSES, numbering=not compact)
    para(f"Джерело: {data['source'].rstrip('.')}.", WD_ALIGN_PARAGRAPH.LEFT, size=12)
    if data.get("note"):
        para(f"Примітка: {data['note']}", WD_ALIGN_PARAGRAPH.LEFT, size=12)
    return t, t2
