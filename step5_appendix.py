"""
Крок 5. Таблиці фінансової звітності ТОВ «ОККО-ДРАЙВ» для додатка курсової, у вигляді бланків форм № 1 і № 2.

Одна таблиця = один звітний рік (2023, 2024, 2025). Для кожного року береться оригінальний звіт
з data/1_extracted (крок 1): спершу Держстат, а якщо його немає — xlsx з Опендатаботу.
Шапку (назва, територія, КАТОТТГ, КОПФГ, КВЕД, адреса) взято з самого звіту.

Щоб мати окремі звіти за 2023 і 2024 рр. з Держстату, завантажте з набору
«Фінансова звітність підприємств (річна)» на data.gov.ua архіви за 2023 і 2024 рр.
і додайте їхні папки в DERZHSTAT_SOURCES у common.py. Потім: step1 → step2 → step5.

Результат: output/Додаток_А_фінзвітність_ОККО-ДРАЙВ.docx

Запуск:  python3 step5_appendix.py
"""
import re
from pathlib import Path

from docx import Document
from docx.shared import Cm

from common import EXTRACTED_DIR, REFERENCE_DIR, ROOT, read_csv
from forms_appendix import add_year_table
from step1_extract import read_xlsx

COMPANY = "ОККО-ДРАЙВ"
YEARS = [2023, 2024, 2025]
OUT = ROOT / "output" / "Додаток_А_фінзвітність_ОККО-ДРАЙВ.docx"
SOURCE_TEXT = {
    "Держстат": "фінансова звітність підприємства за {y} р., Державна служба статистики України (data.gov.ua)",
    "Опендатабот": "фінансова звітність підприємства за {y} р., Опендатабот",
}


def num(text):
    text = (text or "").replace(" ", "").replace("\xa0", "")
    if text in ("", "-"):
        return None
    try:
        return float(text)
    except ValueError:
        return None


def pick_report(reports, year, form):
    """Найпізніше подання за рік і форму; Держстат має перевагу над Опендатаботом."""
    cands = [r for r in reports if r["компанія"] == COMPANY and r["звітний рік"] == str(year)
             and r["форма"] == form and r["джерело"] in SOURCE_TEXT]
    if not cands:
        return None
    cands.sort(key=lambda r: (r["джерело"] == "Держстат", r["дата подання"], int(r["№ документа"] or 0)))
    return cands[-1]


def header_from_fields(f):
    return {
        "name": f.get("FIRM_NAME", "").replace('"', "«", 1).replace('"', "»", 1),
        "edrpou": f.get("FIRM_EDRPOU", ""), "terr": f.get("FIRM_TERR", ""), "katottg": f.get("KATOTTG", ""),
        "opf": f.get("FIRM_OPFNM", ""), "kopfg": f.get("FIRM_OPFCD", ""),
        "kved": f.get("FIRM_KVED", ""), "kvednm": f.get("FIRM_KVEDNM", ""), "address": f.get("FIRM_ADR", ""),
    }


def header_from_xlsx(path):
    """Шапка бланку з xlsx Опендатаботу: ліва колонка — «Назва: значення», праворуч — коди."""
    _, rows = read_xlsx(path)
    h = {}
    labels = {"Підприємство": "name", "Територія": "terr", "Організаційно-правова форма господарювання": "opf",
              "Вид економічної діяльності": "kvednm", "Адреса, телефон": "address"}
    codes = {"ЄДРПОУ": "edrpou", "КАТОТТГ": "katottg", "КОПФГ": "kopfg", "КВЕД": "kved"}
    for r in rows[:25]:
        a = r.get("A", "")
        for lab, key in labels.items():
            if a.startswith(lab + ":"):
                h[key] = a.split(":", 1)[1].strip()
        for lab, key in codes.items():
            if lab in r.get("C", ""):
                h[key] = r.get("D", "").strip()
    h["name"] = h.get("name", "").replace('"', "«", 1).replace('"', "»", 1)
    return h


def main():
    reports = read_csv(EXTRACTED_DIR / "reports.csv")
    fields = {}
    for row in read_csv(EXTRACTED_DIR / "fields.csv"):
        fields.setdefault(row["id звіту"], {})[row["поле"]] = row["значення"]
    names = {r["код"]: r["назва"] for r in read_csv(REFERENCE_DIR / "row_names.csv")}

    doc = Document()
    for s in doc.sections:
        s.page_width, s.page_height = Cm(21), Cm(29.7)
        s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Cm(2.5), Cm(1), Cm(2), Cm(2)
    for i, y in enumerate(YEARS, 1):
        r1, r2 = pick_report(reports, y, "001"), pick_report(reports, y, "002")
        if not r1 or not r2:
            print(f"  ! за {y} р. немає форм 1 і 2, пропускаю")
            continue
        f1f, f2f = fields[r1["id"]], fields[r2["id"]]
        f1 = {k[1:]: (num(f1f.get("A" + k[1:])), num(f1f.get("B" + k[1:])))
              for k in f1f if re.fullmatch(r"[AB]1\d{3}", k)}
        f2 = {k[1:]: (num(f2f.get("A" + k[1:])), num(f2f.get("B" + k[1:])))
              for k in f2f if re.fullmatch(r"[AB]2\d{3}", k)}
        if r1["джерело"] == "Держстат":
            header = header_from_fields(f1f)
        else:
            header = header_from_xlsx(EXTRACTED_DIR / r1["оригінал"])
        data = {"year": y, "header": header, "f1": f1, "f2": f2,
                "source": SOURCE_TEXT[r1["джерело"]].format(y=y)}
        if i > 1:
            doc.add_page_break()
        add_year_table(doc, data, names, label=f"Таблиця А.{i}")
        print(f"  ✓ {y}: {r1['джерело']} ({r1['id']}, {r2['id']})")
    OUT.parent.mkdir(exist_ok=True)
    doc.save(OUT)
    print(f"\nКрок 5 готово → {OUT}")


if __name__ == "__main__":
    main()
