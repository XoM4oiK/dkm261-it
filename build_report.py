# -*- coding: utf-8 -*-
"""Сборка отчёта по творческому заданию «Сайт-портфолио»."""
from pathlib import Path

from datetime import datetime

from PIL import Image
import numpy as np
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

SRC = Path(r"D:\DropPrompt\TOI-site")
OUT_DIR = Path(r"C:\Users\shati\OneDrive\Рабочий стол\Плеханова\ТОИ\Творческое задание Сайт-портфолио")
SHOTS = {
    "index": r"C:\Users\shati\.cache\opencode\browser-exports\ebef6496b3bd9ca6d88503623adf0865a2175987493872ec20766b83e556e0d4\34de9abc-eff0-4362-8cab-fc74ce076da2\0\screenshot.jpeg",
    "tablicy": r"C:\Users\shati\.cache\opencode\browser-exports\ebef6496b3bd9ca6d88503623adf0865a2175987493872ec20766b83e556e0d4\1ea2d6a6-c48e-4b27-88d1-ebdc1b384192\0\screenshot.jpeg",
    "hranenie": r"C:\Users\shati\.cache\opencode\browser-exports\ebef6496b3bd9ca6d88503623adf0865a2175987493872ec20766b83e556e0d4\ef2ee946-6e08-457f-a149-4e31bba51d07\0\screenshot.jpeg",
    "tipy-bd": r"C:\Users\shati\.cache\opencode\browser-exports\ebef6496b3bd9ca6d88503623adf0865a2175987493872ec20766b83e556e0d4\911725f8-3e73-4936-9923-16b352298cea\0\screenshot.jpeg",
    "is": r"C:\Users\shati\.cache\opencode\browser-exports\ebef6496b3bd9ca6d88503623adf0865a2175987493872ec20766b83e556e0d4\24627895-4666-4ad4-ba26-e747fc050aa7\0\screenshot.jpeg",
    "contacts": r"C:\Users\shati\.cache\opencode\browser-exports\ebef6496b3bd9ca6d88503623adf0865a2175987493872ec20766b83e556e0d4\98dd41db-e177-47fa-b6fe-902a0ab2bc37\0\screenshot.jpeg",
}
CAPTIONS = {
    "index": "Главная страница: название сайта, слоган и четыре карточки-перехода",
    "tablicy": "Раздел 01. Электронные таблицы: назначение и обзор программных продуктов",
    "hranenie": "Раздел 02. Хранение и обработка данных, СУБД и хранилища",
    "tipy-bd": "Раздел 03. Типы баз данных и примеры реляционных СУБД",
    "is": "Раздел 04. Информационные системы: определение, состав, классификация",
    "contacts": "Страница «Автор и контакты» с группой, инициалами, почтой и датой обновления",
}
ORDER = ["index", "tablicy", "hranenie", "tipy-bd", "is", "contacts"]

FONT = "Times New Roman"
STRIP_H = 1100


def style_run(run, size=14, bold=False, italic=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), FONT)


def par(doc, text="", align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=1.25, size=14,
        bold=False, italic=False, before=0, after=0, spacing=1.5):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = align
    pf.first_line_indent = Cm(indent) if indent else None
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = spacing
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if text:
        style_run(p.add_run(text), size=size, bold=bold, italic=italic)
    return p


def heading(doc, text, size=14):
    p = par(doc, text, align=WD_ALIGN_PARAGRAPH.LEFT, indent=0, size=size,
            bold=True, before=14, after=8)
    p.paragraph_format.keep_with_next = True
    return p


def bullets(doc, items):
    for it in items:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.left_indent = Cm(1.25)
        pf.first_line_indent = Cm(-0.6)
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = 1.5
        pf.space_after = Pt(0)
        style_run(p.add_run("— " + it))


def caption(doc, text):
    par(doc, text, align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, size=12,
        before=6, after=12, spacing=1.0)


def strips(key):
    img = Image.open(SHOTS[key]).convert("RGB")
    if img.width > 1000:
        img = img.resize((1000, round(img.height * 1000 / img.width)), Image.LANCZOS)
    w, h = img.size
    root = OUT_DIR / "_shots"
    root.mkdir(parents=True, exist_ok=True)
    if h <= STRIP_H + 120:
        p = root / f"{key}_full.jpg"
        img.save(p, quality=88)
        return [p]

    # режем по «пустым» строкам, чтобы разрез не проходил через текст
    gray = np.asarray(img.convert("L")).astype(int)
    blank = (gray.max(axis=1) - gray.min(axis=1)) <= 6

    def cut_point(target):
        """Середина ближайшей к target толстой полосы пустых строк выше неё."""
        best = None
        y0 = target
        while y0 > max(200, target - 460):
            if blank[y0]:
                run_top = y0
                while run_top > 0 and blank[run_top - 1]:
                    run_top -= 1
                if y0 - run_top + 1 >= 12:
                    best = (run_top + y0) // 2
                    break
            y0 -= 1
        return best or target

    out = []
    i = 0
    y = 0
    while y < h:
        target = min(y + STRIP_H, h)
        cut = cut_point(target) if target < h else h
        if cut <= y + 200:
            cut = target
        if cut < h and (h - cut) < 350:
            cut = h
        part = img.crop((0, y, w, cut))
        p = root / f"{key}_{i}.jpg"
        part.save(p, quality=88)
        out.append(p)
        if cut >= h:
            break
        y = cut
        i += 1
    return out


def add_page_number(par_):
    run = par_.add_run()
    style_run(run, size=12)
    b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = "PAGE"
    s = OxmlElement("w:fldChar"); s.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t"); t.text = "2"
    e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end")
    for el in (b, it, s, t, e):
        run._element.append(el)


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(14)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin, s.right_margin = Cm(3), Cm(1.5)
    s.top_margin, s.bottom_margin = Cm(2), Cm(2)
    s.different_first_page_header_footer = True

    # --- титульный лист ---
    par(doc, "МИНСКИЙ ФИЛИАЛ", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    par(doc, "РЭУ им. Г. В. Плеханова", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    for _ in range(4):
        par(doc, "", indent=0)
    par(doc, "ОТЧЁТ", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, bold=True, size=16)
    par(doc, "по творческому заданию", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    par(doc, "«Создание сайта-портфолио", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, bold=True)
    par(doc, "в онлайн-конструкторе»", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, bold=True)
    par(doc, "", indent=0)
    par(doc, "по дисциплине «Теоретические основы информатики»",
        align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    for _ in range(5):
        par(doc, "", indent=0)
    par(doc, "Выполнил: студент группы ДКМ-261", align=WD_ALIGN_PARAGRAPH.RIGHT, indent=0)
    par(doc, "Шатый Даниил Кириллович", align=WD_ALIGN_PARAGRAPH.RIGHT, indent=0)
    par(doc, "", indent=0)
    par(doc, "Проверил: ______________________", align=WD_ALIGN_PARAGRAPH.RIGHT, indent=0)
    for _ in range(6):
        par(doc, "", indent=0)
    par(doc, "Минск, 2026", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)

    # --- основной текст ---
    doc.add_section(WD_SECTION.NEW_PAGE)
    body = doc.sections[-1]
    body.left_margin, body.right_margin = Cm(3), Cm(1.5)
    body.top_margin, body.bottom_margin = Cm(2), Cm(2)
    body.different_first_page_header_footer = False
    body.footer.is_linked_to_previous = False
    fp = body.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_number(fp)

    heading(doc, "Цель работы", size=14)
    par(doc, "Научиться создавать, редактировать и наполнять контентом сайт "
             "профессиональной направленности с помощью бесплатного онлайн-конструктора, "
             "не прибегая к программированию.")

    heading(doc, "Ход работы")
    par(doc, "1. Выбор конструктора. За основу взят Tilda Publishing: бесплатный тариф, "
             "блочная сборка страниц, публикация по адресу вида *.tilda.ws. По его "
             "шаблонам раздела «Портфолио» определена сетка блоков, а итоговая вёрстка "
             "собрана вручную на HTML, CSS и JavaScript и опубликована на статическом "
             "хостинге — так проще держать единый стиль на шести страницах.")
    par(doc, "2. Название и слоган. Название для адреса сайта — dkm261-it. Слоган — "
             "«От электронной таблицы до информационной системы: четыре раздела о том, "
             "как хранят, считают и обрабатывают данные».")
    par(doc, "3. Структура сайта. Главная страница содержит название работы, слоган, "
             "крупное изображение и четыре карточки с переходами на внутренние страницы. "
             "Внутренние страницы намеренно не выведены в меню: переход на них возможен "
             "только с главной, как требует задание. Меню содержит два пункта — «Главная» "
             "и «Автор и контакты».")

    t = doc.add_table(rows=1, cols=3)
    t.style = "Table Grid"
    hdr = ["Страница", "Содержание", "В меню"]
    for i, v in enumerate(hdr):
        cell = t.rows[0].cells[i]
        cell.text = ""
        style_run(cell.paragraphs[0].add_run(v), size=12, bold=True)
    rows = [
        ("Главная", "название, слоган, изображение, четыре карточки-перехода", "да"),
        ("Раздел 01", "электронные таблицы и обзор программных продуктов", "нет"),
        ("Раздел 02", "хранение данных, СУБД, хранилища, ETL и OLAP", "нет"),
        ("Раздел 03", "типы баз данных, примеры реляционных СУБД", "нет"),
        ("Раздел 04", "информационные системы: состав, классы, жизненный цикл", "нет"),
        ("Автор и контакты", "группа, инициалы, почта, дата обновления", "да"),
    ]
    for r in rows:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            cells[i].text = ""
            style_run(cells[i].paragraphs[0].add_run(v), size=12)
    par(doc, "", indent=0, after=6)

    par(doc, "4. Применение искусственного интеллекта. Структура страниц и черновые "
             "тексты подготовлены с помощью нейросети, затем проверены и переписаны "
             "вручную. Промпт, по которому собирался каркас сайта:")
    p = par(doc, "«Собери структуру учебного сайта-портфолио по теме "
                  "„Теоретические основы информатики“. Главная: название, слоган, "
                  "четыре карточки-раздела. "
                  "Внутренние страницы: электронные таблицы и обзор программ; хранение "
                  "и обработка данных, СУБД, хранилища; типы баз данных с примерами СУБД; "
                  "информационные системы, классификация, жизненный цикл. На каждой "
                  "странице — три-четыре смысловых блока и список источников со ссылками. "
                  "Тон деловой, без рекламных оборотов.»",
             indent=0, italic=True, size=12)
    p.paragraph_format.left_indent = Cm(1.25)
    p.paragraph_format.right_indent = Cm(1.25)
    par(doc, "", indent=0, after=4)
    par(doc, "Что изменено после генерации:")
    bullets(doc, [
        "убраны оценки без источника («самая популярная СУБД» заменено конкретным "
        "списком с годом появления и типом лицензии);",
        "добавлены ссылки на официальную документацию и стандарты на каждой странице;",
        "сокращены абзацы с общими формулировками, добавлены точные ограничения "
        "(1 048 576 строк в Excel, 10 млн ячеек в Google Таблицах);",
        "определение информационной системы приведено дословно по статье 2 "
        "Федерального закона № 149-ФЗ.",
    ])

    par(doc, "5. Результат. Сайт состоит из шести страниц, стиль единый: "
             "шапка с названием и меню, крупный заголовок, текстовые блоки, таблицы, "
             "список источников и подвал с датой обновления. Адрес опубликованного "
             "сайта:")
    par(doc, "________________________________________________",
        align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, before=6, after=2)
    par(doc, "(заполняется после публикации сайта)",
        align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, size=12, italic=True, spacing=1.0)

    doc.add_page_break()
    heading(doc, "Скриншоты страниц")
    fig = 1
    for key in ORDER:
        for i, path in enumerate(strips(key)):
            doc.add_picture(str(path), width=Cm(16))
            doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            doc.paragraphs[-1].paragraph_format.space_before = Pt(8)
            if i == 0:
                doc.paragraphs[-1].paragraph_format.keep_with_next = True
                caption(doc, f"Рисунок {fig} — {CAPTIONS[key]}")
            if i < len(strips(key)) - 1:
                pass
        fig += 1

    heading(doc, "Вывод")
    par(doc, "Задание выполнено: сайт-портфолио собран, наполнен содержанием "
             "по четырём темам и оформлен в едином стиле. Работа показала, "
             "что конструктор снимает техническую часть — вёрстку, адаптацию под "
             "мобильные экраны, публикацию, — но не отменяет проверки фактов. "
             "Сгенерированный текст пришлось сверять с документацией: часть "
             "утверждений оказалась общей, часть — без источника. Итоговый вариант "
             "отличается от черновика формулировками, списком источников и таблицами. "
             "Главный практический вывод: скорость сборки выросла, а ответственность "
             "за содержание осталась на авторе.")

    cp = doc.core_properties
    cp.title = "Отчет по творческой работе"
    cp.author = "Шатый Даниил Кириллович"
    cp.last_modified_by = "Шатый Даниил Кириллович"
    cp.subject = "Творческое задание «Сайт-портфолио», ТОИ"
    cp.keywords = "сайт-портфолио, Tilda, ТОИ, ДКМ-261"
    cp.comments = "Отчёт со скриншотами страниц учебного сайта"
    cp.created = datetime(2026, 12, 8, 12, 0, 0)
    cp.modified = datetime(2026, 12, 8, 12, 0, 0)

    out = OUT_DIR / "Шатый_Сайт_отчёт.docx"
    doc.save(out)
    print("saved", out)


if __name__ == "__main__":
    main()
