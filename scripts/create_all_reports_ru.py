#!/usr/bin/env python3
"""Generate 12 Russian lab reports (Word) from photo data, without seals."""

from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

OUT_DIR = Path("/workspace/documents/reports_ru")
ART_DIR = Path("/opt/cursor/artifacts/reports_ru")


def set_run_font(run, name="Times New Roman", size=10, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:eastAsia"), name)


def set_table_borders(table, sz="8"):
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = borders.find(qn(f"w:{edge}"))
        if el is None:
            el = OxmlElement(f"w:{edge}")
            borders.append(el)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")


def clear_p(p):
    for child in list(p._p):
        if child.tag != qn("w:pPr"):
            p._p.remove(child)


def cell_text(cell, text, *, size=9, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, center_v=True):
    clear_p(cell.paragraphs[0])
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold)
    if center_v:
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def cell_parts(cell, parts, *, align=WD_ALIGN_PARAGRAPH.LEFT, size=9):
    clear_p(cell.paragraphs[0])
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    for text, bold in parts:
        run = p.add_run(text)
        set_run_font(run, size=size, bold=bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_title(doc, text, size=14):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(8)
    run = p.add_run(text)
    set_run_font(run, size=size, bold=True)


def add_line(doc, text, *, align=WD_ALIGN_PARAGRAPH.LEFT, size=10, bold=False, after=2):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(after)
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold)
    return p


def setup_page(doc, margins=1.5):
    s = doc.sections[0]
    s.page_width = Cm(21.0)
    s.page_height = Cm(29.7)
    s.left_margin = Cm(margins)
    s.right_margin = Cm(margins)
    s.top_margin = Cm(1.4)
    s.bottom_margin = Cm(1.2)


def merge(row, a, b):
    c = row.cells[a]
    for i in range(a + 1, b + 1):
        c.merge(row.cells[i])
    return c


def save(doc, name):
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    ART_DIR.mkdir(parents=True, exist_ok=True)
    p1 = OUT_DIR / name
    p2 = ART_DIR / name
    doc.save(str(p1))
    doc.save(str(p2))
    print("OK", name)
    return p1


# ---------------------------------------------------------------------------
# 01 Room-temp tensile (page 2)
# ---------------------------------------------------------------------------
def report_01():
    doc = Document()
    setup_page(doc, 1.2)
    add_line(doc, "№ отчёта: 2605Y010LA02", size=10)
    add_line(doc, "EHEC D&TC C No. 82-3", align=WD_ALIGN_PARAGRAPH.RIGHT, size=9)
    add_title(doc, "Протокол испытаний механических свойств", 13)

    t = doc.add_table(rows=4, cols=2)
    set_table_borders(t)
    rows = [
        ("Тип испытания", "Растяжение при комнатной температуре"),
        ("Стандарт испытаний", "ASTM A370-24a"),
        ("Место испытаний", "Испытательная лаборатория центра испытаний"),
        ("Прочее", "/"),
    ]
    for i, (a, b) in enumerate(rows):
        cell_text(t.rows[i].cells[0], a, bold=True, size=9)
        cell_text(t.rows[i].cells[1], b, size=9)

    doc.add_paragraph()
    headers = [
        "№ образца",
        "№ пользователя",
        "Информация об отборе",
        "Состояние образца",
        "Тип образца",
        "Темп. (°C)",
        "Su (МПа)",
        "Ys0.2 (МПа)",
        "Относит. удлинение (%)",
        "Относит. сужение (%)",
    ]
    data = [
        ["2605Y010A001", "Наружное кольцо 3 ч", "Тангенциальное", "/", "/", "26.5", "1220", "1180", "27", "67"],
        ["2605Y010A002", "Наружное кольцо 9 ч", "Тангенциальное", "/", "/", "26.5", "1230", "1180", "27", "68"],
        ["2605Y010A003", "Среднее кольцо 3 ч", "Тангенциальное", "/", "/", "26.5", "1280", "1230", "24", "65"],
        ["2605Y010A004", "Среднее кольцо 9 ч", "Тангенциальное", "/", "/", "26.5", "1270", "1230", "25", "66"],
        ["2605Y010A005", "Внутреннее кольцо 3 ч", "Тангенциальное", "/", "/", "26.5", "1350", "1300", "19", "62"],
        ["2605Y010A006", "Внутреннее кольцо 9 ч", "Тангенциальное", "/", "/", "26.5", "1320", "1230", "21", "65"],
    ]
    t2 = doc.add_table(rows=1 + len(data), cols=10)
    set_table_borders(t2)
    for i, h in enumerate(headers):
        cell_text(t2.rows[0].cells[i], h, bold=True, size=7, align=WD_ALIGN_PARAGRAPH.CENTER)
    for r, row in enumerate(data, 1):
        for c, val in enumerate(row):
            cell_text(t2.rows[r].cells[c], val, size=7, align=WD_ALIGN_PARAGRAPH.CENTER)

    doc.add_paragraph()
    add_line(doc, "Технические требования: Ys0.2 ≥ 1140 МПа, Su ≥ 1170 МПа, A ≥ 19%, Z ≥ 48%.", size=9)
    add_line(doc, "Заключение: Результаты соответствуют требованиям приёмки.", size=9, bold=True)
    add_line(
        doc,
        "Примечание: Управление по методу (4), до текучести: 2.25 mm/mm/min, после текучести: 18 mm/min.",
        size=8,
    )
    add_line(doc, "--------------------(ниже данных испытаний нет)--------------------", align=WD_ALIGN_PARAGRAPH.CENTER, size=8)
    ft = doc.add_table(rows=2, cols=3)
    set_table_borders(ft)
    cell_text(ft.rows[0].cells[0], "Составил: Ли Минъюань", size=9)
    cell_text(ft.rows[0].cells[1], "Проверил: Фу Сылун", size=9)
    cell_text(ft.rows[0].cells[2], "Утвердил:", size=9)
    cell_text(ft.rows[1].cells[0], "Дата: 2026-05-12", size=9)
    cell_text(ft.rows[1].cells[1], "Дата: 2026-05-12", size=9)
    cell_text(ft.rows[1].cells[2], "Дата: 2026-05-12", size=9)
    add_line(doc, "Стр. 2/2", align=WD_ALIGN_PARAGRAPH.CENTER, size=9)
    return save(doc, "01_Mehanicheskie_svoystva_komnatnaya_temp_2605Y010LA02.docx")


# ---------------------------------------------------------------------------
# 02 High-temp tensile
# ---------------------------------------------------------------------------
def report_02():
    doc = Document()
    setup_page(doc, 1.2)
    add_line(doc, "№ отчёта: 2605Y010LA01", size=10)
    add_line(doc, "EHEC D&TC C No. 82-3", align=WD_ALIGN_PARAGRAPH.RIGHT, size=9)
    add_title(doc, "Протокол испытаний на растяжение при повышенной температуре", 12)

    t = doc.add_table(rows=4, cols=2)
    set_table_borders(t)
    for i, (a, b) in enumerate(
        [
            ("Тип испытания", "Растяжение при повышенной температуре"),
            ("Стандарт испытаний", "GB/T 228.2-2015"),
            ("Место испытаний", "Испытательная лаборатория центра испытаний"),
            ("Прочее", "/"),
        ]
    ):
        cell_text(t.rows[i].cells[0], a, bold=True, size=9)
        cell_text(t.rows[i].cells[1], b, size=9)

    doc.add_paragraph()
    headers = [
        "№ образца",
        "№ пользователя",
        "Информация об отборе",
        "Состояние образца",
        "Тип образца",
        "Темп. (°C)",
        "Rm (МПа)",
        "Rp0.2 (МПа)",
        "A (%)",
        "Z (%)",
    ]
    data = [
        ["2605Y010A007", "Внутреннее кольцо 3 ч", "Тангенциальное", "/", "/", "100", "1176", "1124", "17.0", "66"],
        ["2605Y010A008", "Внутреннее кольцо 6 ч", "Тангенциальное", "/", "/", "100", "1143", "1098", "20.0", "63"],
        ["2605Y010A009", "Внутреннее кольцо 9 ч", "Тангенциальное", "/", "/", "100", "1179", "1122", "17.5", "66"],
        ["2605Y010A010", "Внутреннее кольцо 12 ч", "Тангенциальное", "/", "/", "100", "1184", "1141", "24.0", "64"],
    ]
    t2 = doc.add_table(rows=1 + len(data) + 3, cols=10)
    set_table_borders(t2)
    for i, h in enumerate(headers):
        cell_text(t2.rows[0].cells[i], h, bold=True, size=7, align=WD_ALIGN_PARAGRAPH.CENTER)
    for r, row in enumerate(data, 1):
        for c, val in enumerate(row):
            cell_text(t2.rows[r].cells[c], val, size=7, align=WD_ALIGN_PARAGRAPH.CENTER)

    # tech / conclusion / remarks spanning
    for idx, (label, val) in enumerate(
        [
            ("Технические требования", "/"),
            ("Заключение", "/"),
            ("Примечание", "Управление по методу B, до текучести: 0.15 mm/min, после текучести: 3 mm/min."),
        ],
        start=1 + len(data),
    ):
        c0 = merge(t2.rows[idx], 0, 1)
        cell_text(c0, label, bold=True, size=8)
        c1 = merge(t2.rows[idx], 2, 9)
        cell_text(c1, val, size=8)

    add_line(doc, "--------------------(ниже данных испытаний нет)--------------------", align=WD_ALIGN_PARAGRAPH.CENTER, size=8)
    ft = doc.add_table(rows=2, cols=3)
    set_table_borders(ft)
    cell_text(ft.rows[0].cells[0], "Составил: Фу Сылун", size=9)
    cell_text(ft.rows[0].cells[1], "Проверил: Шэн Яогэ", size=9)
    cell_text(ft.rows[0].cells[2], "Утвердил:", size=9)
    for i in range(3):
        cell_text(ft.rows[1].cells[i], "Дата: 2026-05-12", size=9)
    add_line(doc, "Стр. 2/2", align=WD_ALIGN_PARAGRAPH.CENTER, size=9)
    return save(doc, "02_Rastyazhenie_povyshennaya_temp_2605Y010LA01.docx")


# ---------------------------------------------------------------------------
# Impact reports helper
# ---------------------------------------------------------------------------
def impact_report(filename, forging_pos_ru, results, acceptance="P900-2602", date="2026/5/14"):
    doc = Document()
    setup_page(doc, 1.5)
    add_line(doc, "Центр испытаний", align=WD_ALIGN_PARAGRAPH.CENTER, size=10, bold=True)
    add_line(doc, "YLT/QR 16-012 2021 A/0                    A/3", align=WD_ALIGN_PARAGRAPH.RIGHT, size=8)
    add_title(doc, "Протокол испытаний на ударный изгиб", 14)

    meta = [
        ("№ чертежа", "IRT-006", "№ плавки", "D255140"),
        ("Наименование", "Бандажное кольцо 50 МВт", "№ поковки", f"IRT26006-01 {forging_pos_ru}"),
        (
            "Техническое соглашение",
            "JB/T 7030-2014",
            "Состояние термообработки",
            "Закалка на твёрдый раствор + снятие напряжений",
        ),
        ("Материал", "1Mn18Cr18N", "Стандарт изделия", "JB/T 7030-2014"),
        ("Критерии приёмки", acceptance, "Состояние обработки", "Черновая механическая обработка"),
        ("Тип испытательной машины", "JB-300W", "Температура испытания", "24°C"),
    ]
    t = doc.add_table(rows=len(meta) + 1, cols=4)
    set_table_borders(t)
    for i, (l1, v1, l2, v2) in enumerate(meta):
        cell_text(t.rows[i].cells[0], l1, bold=True, size=8)
        cell_text(t.rows[i].cells[1], v1, size=8)
        cell_text(t.rows[i].cells[2], l2, bold=True, size=8)
        cell_text(t.rows[i].cells[3], v2, size=8)
    # notch row
    c = merge(t.rows[len(meta)], 0, 0)
    cell_text(t.rows[len(meta)].cells[0], "Тип надреза", bold=True, size=8)
    c2 = merge(t.rows[len(meta)], 1, 3)
    cell_text(c2, "V-образный (тип V), h=2 мм", size=8)

    doc.add_paragraph()
    rt = doc.add_table(rows=5, cols=3)
    set_table_borders(rt)
    for i, h in enumerate(["№", "Энергия удара KV₂ (Дж)", "Ударная вязкость (Дж/см²)"]):
        cell_text(rt.rows[0].cells[i], h, bold=True, size=9, align=WD_ALIGN_PARAGRAPH.CENTER)
    for r, row in enumerate(results, 1):
        for c, val in enumerate(row):
            cell_text(rt.rows[r].cells[c], val, size=9, align=WD_ALIGN_PARAGRAPH.CENTER)

    doc.add_paragraph()
    add_line(doc, "Результат испытания: Годен (OK)", size=10, bold=True)
    ft = doc.add_table(rows=1, cols=3)
    set_table_borders(ft)
    cell_text(ft.rows[0].cells[0], "Испытатель: Вань Чэн", size=9)
    cell_text(ft.rows[0].cells[1], "Проверил: Ян Пань", size=9)
    cell_text(ft.rows[0].cells[2], f"Дата испытания: {date}", size=9)
    return save(doc, filename)


def report_03():
    return impact_report(
        "03_Udarnyy_izgib_vnutr_kolco_0ch.docx",
        "Внутреннее кольцо 0 ч",
        [
            ["Внутреннее кольцо 0 ч-1", "125.0", "156.0"],
            ["Внутреннее кольцо 0 ч-2", "129.0", "161.0"],
            ["Внутреннее кольцо 0 ч-3", "113.0", "141.5"],
            ["Среднее", "122.5", "153.1"],
        ],
        acceptance="JB/T 7030-2014",
    )


def report_04():
    return impact_report(
        "04_Udarnyy_izgib_vnutr_kolco_3ch.docx",
        "Внутреннее кольцо 3 ч",
        [
            ["Внутреннее кольцо 3 ч-1", "133.6", "167.0"],
            ["Внутреннее кольцо 3 ч-2", "106.9", "133.6"],
            ["Внутреннее кольцо 3 ч-3", "120.2", "150.2"],
            ["Среднее", "120.0", "150.0"],
        ],
    )


def report_05():
    return impact_report(
        "05_Udarnyy_izgib_vnutr_kolco_6ch.docx",
        "Внутреннее кольцо 6 ч",
        [
            ["Внутреннее кольцо 6 ч-1", "126.3", "157.9"],
            ["Внутреннее кольцо 6 ч-2", "124.3", "155.4"],
            ["Внутреннее кольцо 6 ч-3", "130.4", "163.0"],
            ["Среднее", "127.0", "158.8"],
        ],
    )


def report_06():
    return impact_report(
        "06_Udarnyy_izgib_vnutr_kolco_9ch.docx",
        "Внутреннее кольцо 9 ч",
        [
            ["Внутреннее кольцо 9 ч-1", "120.5", "150.6"],
            ["Внутреннее кольцо 9 ч-2", "126.8", "158.5"],
            ["Внутреннее кольцо 9 ч-3", "132.1", "165.1"],
            ["Среднее", "126.5", "158.1"],
        ],
    )


# ---------------------------------------------------------------------------
# 07 Non-metallic inclusions
# ---------------------------------------------------------------------------
def report_07():
    doc = Document()
    setup_page(doc)
    add_line(doc, "YLT/QR 16-018 2021                                              A/0", size=8)
    add_title(doc, "Оценка неметаллических включений", 14)

    meta = [
        ("№ чертежа", "IRT-006", "Состояние термообработки", "Закалка на твёрдый раствор + снятие напряжений"),
        ("№ плавки", "D255140", "Наименование", "Бандажное кольцо 50 МВт"),
        ("Техническое соглашение", "P900-2602", "№ поковки", "IRT26006-01"),
        ("Нормы приёмки", "P900-2602", "Материал", "1Mn18Cr18N"),
    ]
    t = doc.add_table(rows=5, cols=4)
    set_table_borders(t)
    for i, (l1, v1, l2, v2) in enumerate(meta):
        cell_text(t.rows[i].cells[0], l1, bold=True, size=8)
        cell_text(t.rows[i].cells[1], v1, size=8)
        cell_text(t.rows[i].cells[2], l2, bold=True, size=8)
        cell_text(t.rows[i].cells[3], v2, size=8)
    cell_text(t.rows[4].cells[0], "Тип/№ оборудования", bold=True, size=8)
    c = merge(t.rows[4], 1, 3)
    cell_text(c, "Axiovert 40 MAT", size=8)

    add_line(doc, "[Место микрофотографии — масштаб 100 мкм]", align=WD_ALIGN_PARAGRAPH.CENTER, size=9, after=8)

    # results: Type A/B/C/D fine/coarse + DS
    rt = doc.add_table(rows=3, cols=10)
    set_table_borders(rt)
    # header row 0
    labels = [
        ("№ плавки", 0, 0),
        ("Тип A", 1, 2),
        ("Тип B", 3, 4),
        ("Тип C", 5, 6),
        ("Тип D", 7, 8),
        ("Тип DS", 9, 9),
    ]
    # simpler fill
    cell_text(rt.rows[0].cells[0], "№ плавки", bold=True, size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    for start, name in [(1, "Тип A"), (3, "Тип B"), (5, "Тип C"), (7, "Тип D")]:
        m = merge(rt.rows[0], start, start + 1)
        cell_text(m, name, bold=True, size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(rt.rows[0].cells[9], "Тип DS", bold=True, size=8, align=WD_ALIGN_PARAGRAPH.CENTER)

    cell_text(rt.rows[1].cells[0], "", size=8)
    for i, s in enumerate(["Тонкий", "Толстый", "Тонкий", "Толстый", "Тонкий", "Толстый", "Тонкий", "Толстый"], 1):
        cell_text(rt.rows[1].cells[i], s, size=7, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(rt.rows[1].cells[9], "—", size=7, align=WD_ALIGN_PARAGRAPH.CENTER)

    vals = ["D255140", "0", "0", "0", "0", "0", "0", "0.5", "0.5", "0"]
    for i, v in enumerate(vals):
        cell_text(rt.rows[2].cells[i], v, size=9, align=WD_ALIGN_PARAGRAPH.CENTER)

    doc.add_paragraph()
    ft = doc.add_table(rows=1, cols=3)
    set_table_borders(ft)
    cell_text(ft.rows[0].cells[0], "Испытатель:", size=9)
    cell_text(ft.rows[0].cells[1], "Проверил:", size=9)
    cell_text(ft.rows[0].cells[2], "Дата: 2026-5-14", size=9)
    return save(doc, "07_Nemetallicheskie_vklyucheniya.docx")


# ---------------------------------------------------------------------------
# 08 Grain size
# ---------------------------------------------------------------------------
def report_08():
    doc = Document()
    setup_page(doc)
    add_title(doc, "Отчёт об испытании размера зерна", 14)
    add_title(doc, "Отчёт сравнения со шкалой", 11)
    add_line(doc, "Дата печати: 09 апреля 2026 г.", align=WD_ALIGN_PARAGRAPH.RIGHT, size=9)

    t = doc.add_table(rows=3, cols=4)
    set_table_borders(t)
    for i, h in enumerate(["Название изображения", "Увеличение", "Стандарт сравнения", "Класс сравнения"]):
        cell_text(t.rows[0].cells[i], h, bold=True, size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(t.rows[1].cells[0], "Размер зерна.bmp", size=8)
    cell_text(t.rows[1].cells[1], "100", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(
        t.rows[1].cells[2],
        "GB6394-2002 Средний размер зерна металлов / зёрна с двойниками, слабое травление",
        size=7,
    )
    cell_text(t.rows[1].cells[3], "Класс 4", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(t.rows[2].cells[0], "Итого: 1", size=8)
    cell_text(t.rows[2].cells[1], "", size=8)
    c = merge(t.rows[2], 2, 3)
    cell_text(c, "Мин. класс: 4    Макс. класс: 4    Средний класс: 4", size=8)

    add_line(
        doc,
        "Информация: Размер зерна.bmp, увеличение 100×, GB6394-2002, класс 4",
        size=8,
        after=6,
    )
    add_line(doc, "[Микрофотография — 50.00 мкм]          [Эталонная шкала — класс 4, ×100]", align=WD_ALIGN_PARAGRAPH.CENTER, size=9)
    add_line(doc, "Изображение: Размер зерна.bmp          Изображение диаграммы (Класс 4)", align=WD_ALIGN_PARAGRAPH.CENTER, size=8)
    add_line(doc, "Серия изображений 11 | Зёрна с двойниками (слабое травление) | ×100 Класс 4", align=WD_ALIGN_PARAGRAPH.CENTER, size=8)
    add_line(doc, "Стр. 1 из 1", align=WD_ALIGN_PARAGRAPH.CENTER, size=9)
    return save(doc, "08_Razmer_zerna.docx")


# ---------------------------------------------------------------------------
# 09 Permeability
# ---------------------------------------------------------------------------
def report_09():
    doc = Document()
    setup_page(doc)
    add_title(doc, "Отчёт о проверке магнитной проницаемости", 14)
    add_line(doc, "Номер файла: YLT/QR 16-053 2026 A/0", size=9)

    t = doc.add_table(rows=10, cols=2)
    set_table_borders(t)
    rows = [
        ("Наименование заказчика", "Ferrum-tandem LTD"),
        ("Материал", "☑ 1Mn18Cr18N    ☐ 50Mn18Cr4WN    ☐ 50Mn18Cr5    ☐ 50Mn18Cr5N"),
        ("Исполнительный стандарт", "☑ ASTM A342    ☐ GB/T 3656-2022"),
        ("Спецификации продукта", "Φ1000 / Φ860×638 мм"),
        (
            "Место отбора проб",
            "☐ Q-конец  ☐ Наружное кольцо  ☐ Среднее кольцо  ☐ Внутреннее кольцо\n☑ B-конец  ☑ Среднее кольцо",
        ),
        ("Технологический процесс", "☐ После закалки на твёрдый раствор    ☑ После снятия напряжений"),
        ("Температура окружающей среды", "24°C"),
        (
            "План испытаний",
            "Баллистический метод измерения магнитной проницаемости с соленоидом",
        ),
        ("Модель устройства", "TS 4000"),
        ("Дата испытания", "29 апреля 2026 г."),
    ]
    for i, (a, b) in enumerate(rows):
        cell_text(t.rows[i].cells[0], a, bold=True, size=8)
        cell_text(t.rows[i].cells[1], b, size=8)

    add_line(doc, "Стандартный образец", bold=True, size=10, after=2)
    r1 = doc.add_table(rows=2, cols=4)
    set_table_borders(r1)
    for i, h in enumerate(["№", "Hs", "μa", "μr"]):
        cell_text(r1.rows[0].cells[i], h, bold=True, size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(r1.rows[1].cells[0], "DT260305", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(r1.rows[1].cells[1], "8000.0 (А/м) / 100.48 (Oe)", size=7, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(r1.rows[1].cells[2], "0.0012574 (мГн/м) / 1.0009233 (Gs/Oe)", size=7, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(r1.rows[1].cells[3], "1.00092 / 1.00092", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)

    add_line(doc, "Испытуемый образец", bold=True, size=10, after=2)
    r2 = doc.add_table(rows=2, cols=4)
    set_table_borders(r2)
    for i, h in enumerate(["№ поковки", "Hs", "μa", "μr"]):
        cell_text(r2.rows[0].cells[i], h, bold=True, size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(r2.rows[1].cells[0], "IRT26006-01", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(r2.rows[1].cells[1], "8000.0 (А/м) / 100.48 (Oe)", size=7, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(r2.rows[1].cells[2], "0.0012570 (мГн/м) / 1.0005700 (Gs/Oe)", size=7, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(r2.rows[1].cells[3], "1.0057 / 1.0057", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)

    doc.add_paragraph()
    ft = doc.add_table(rows=1, cols=3)
    set_table_borders(ft)
    cell_text(ft.rows[0].cells[0], "Испытатель: Сян Тулун", size=9)
    cell_text(ft.rows[0].cells[1], "Проверил: Ян", size=9)
    cell_text(ft.rows[0].cells[2], "Дата: 2026-5-11", size=9)
    return save(doc, "09_Magnitnaya_pronitsaemost.docx")


# ---------------------------------------------------------------------------
# 10 Ultrasonic
# ---------------------------------------------------------------------------
def report_10():
    doc = Document()
    setup_page(doc, 1.2)
    add_line(doc, "Центр испытаний", align=WD_ALIGN_PARAGRAPH.CENTER, size=10, bold=True)
    add_line(doc, "SDIRAETA-JJ-00                    A/1", align=WD_ALIGN_PARAGRAPH.RIGHT, size=8)
    add_title(doc, "Протокол ультразвукового контроля", 13)

    fields = [
        ("Заказчик", "Ferrum-tandem LTD"),
        ("Наименование изделия", "Бандажное кольцо 50 МВт"),
        ("Материал", "1Mn18Cr18N"),
        ("№ чертежа", "IRT-006"),
        ("Технологический процесс", "Ковка, механическая обработка"),
        ("Размеры изделия (мм)", "Φ1001/Φ858×639"),
        ("Состояние термообработки", "Закалка на твёрдый раствор + снятие напряжений"),
        ("Модель прибора", "USM GO+"),
        ("№ прибора", "GOPLS 15020105"),
    ]
    t = doc.add_table(rows=len(fields), cols=2)
    set_table_borders(t)
    for i, (a, b) in enumerate(fields):
        cell_text(t.rows[i].cells[0], a, bold=True, size=8)
        cell_text(t.rows[i].cells[1], b, size=8)

    add_line(doc, "Преобразователи:", bold=True, size=9, after=2)
    pt = doc.add_table(rows=3, cols=4)
    set_table_borders(pt)
    for i, h in enumerate(["", "Тип", "Частота", "Размер"]):
        cell_text(pt.rows[0].cells[i], h, bold=True, size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(pt.rows[1].cells[0], "ПЭП 1", size=8)
    cell_text(pt.rows[1].cells[1], "B2S", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(pt.rows[1].cells[2], "2 МГц", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(pt.rows[1].cells[3], "Φ24", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(pt.rows[2].cells[0], "ПЭП 2", size=8)
    cell_text(pt.rows[2].cells[1], "WB45-2", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(pt.rows[2].cells[2], "2 МГц", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(pt.rows[2].cells[3], "20×22 K1", size=8, align=WD_ALIGN_PARAGRAPH.CENTER)

    params = [
        ("Момент контроля", "После черновой обработки"),
        ("Шероховатость", "1.3 мкм"),
        ("Контактная среда", "Машинное масло"),
        ("Зона контроля", "Внутренняя"),
        ("Объём контроля", "100%"),
        ("Образцы настройки", "Плоскодонное отверстие / V-образный паз"),
        ("Положение ПЭП", "Как показано на схеме"),
        ("Высота амплитуды", "80%"),
        ("Компенсация сканирования", "6 дБ"),
        ("Метод настройки чувствительности", "DAC"),
        (
            "Базовая чувствительность",
            "Продольные волны: плоскодонное отверстие Φ1.6 мм; поперечные волны: V-паз длина 6 мм, глубина 0.6 мм, 60°",
        ),
        ("Норма оценки", "JB/T 7030-2014"),
        ("№ изделия", "IRT26006-01"),
        ("Зафиксированные дефекты", "/"),
        ("Оценка дефектов", "/"),
        ("Заключение", "Годен"),
    ]
    t2 = doc.add_table(rows=len(params), cols=2)
    set_table_borders(t2)
    for i, (a, b) in enumerate(params):
        cell_text(t2.rows[i].cells[0], a, bold=True, size=8)
        cell_text(t2.rows[i].cells[1], b, size=8)

    add_line(doc, "Схема зоны контроля:", bold=True, size=9)
    add_line(
        doc,
        "[Схема 1: радиальное УЗК продольными волнами / осевое УЗК поперечными волнами]  "
        "[Схема 2: окружное УЗК поперечными волнами]",
        size=8,
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )
    add_line(doc, "Заключение по контролю:", bold=True, size=9)
    add_line(
        doc,
        "По результатам ультразвукового контроля сверхнормативных и подлежащих регистрации дефектов "
        "не обнаружено. Соответствует требованиям стандарта JB/T 7030-2014 и технического соглашения "
        "P900-2602. Годен.",
        size=8,
    )
    ft = doc.add_table(rows=1, cols=3)
    set_table_borders(ft)
    cell_text(ft.rows[0].cells[0], "Составил: Сюй Цин, UT-II", size=9)
    cell_text(ft.rows[0].cells[1], "Проверил: Хоу Пэн, UT-III", size=9)
    cell_text(ft.rows[0].cells[2], "Дата отчёта: 13 мая 2026 г.", size=9)
    return save(doc, "10_Ultrazvukovoy_kontrol.docx")


# ---------------------------------------------------------------------------
# 11 Penetrant
# ---------------------------------------------------------------------------
def report_11():
    doc = Document()
    setup_page(doc, 1.2)
    add_line(doc, "Центр испытаний", align=WD_ALIGN_PARAGRAPH.CENTER, size=10, bold=True)
    add_title(doc, "Протокол капиллярного (пенетрантного) контроля", 13)
    add_line(doc, "№ отчёта: 2026IRT-PT-006", size=9)

    # Row packs of 3 cols where possible
    t = doc.add_table(rows=10, cols=6)
    set_table_borders(t)

    def fill_triple(row_idx, items):
        # items: 3 tuples (label, value)
        for i, (lab, val) in enumerate(items):
            cell_text(t.rows[row_idx].cells[i * 2], lab, bold=True, size=7)
            cell_text(t.rows[row_idx].cells[i * 2 + 1], val, size=7)

    # customer full width
    cell_text(t.rows[0].cells[0], "Заказчик", bold=True, size=8)
    c = merge(t.rows[0], 1, 5)
    cell_text(c, "Jiangyin Jinchao International Trade Co., Ltd. (江阴金潮国际贸易有限公司)", size=8)

    fill_triple(
        1,
        [
            ("Наименование изделия", "50 МВт"),
            ("Материал", "1Mn18Cr18N"),
            ("№ чертежа", "IRT-006"),
        ],
    )
    fill_triple(
        2,
        [
            ("Техпроцесс", "Ковка, мехобработка"),
            ("Размеры (мм)", "Φ1001/Φ858×639"),
            ("Термообработка", "Снятие напряжений"),
        ],
    )
    fill_triple(
        3,
        [
            ("Оборудование", "Портативный аэрозоль"),
            ("Контрольный образец", "Тип B"),
            ("Метод контроля", "IIc-d (цветной, растворитель)"),
        ],
    )
    fill_triple(
        4,
        [
            ("Пенетрант", "DPT-5"),
            ("Очиститель", "DPT-5"),
            ("Проявитель", "DPT-5"),
        ],
    )
    fill_triple(
        5,
        [
            ("Момент контроля", "После чистовой обработки"),
            ("Шероховатость", "1.3 мкм"),
            ("Зона контроля", "Все поверхности"),
        ],
    )
    fill_triple(
        6,
        [
            ("Объём контроля", "100%"),
            ("Температура контроля", "25℃"),
            ("Освещённость", "1286 Лк"),
        ],
    )
    fill_triple(
        7,
        [
            ("Нанесение пенетранта", "Распыление"),
            ("Нанесение проявителя", "Распыление"),
            ("Удаление средства", "Протирание"),
        ],
    )
    fill_triple(
        8,
        [
            ("Время пропитки", "15 мин"),
            ("Способ наблюдения", "Визуальный"),
            ("Норма оценки", "JB/T7030-2014"),
        ],
    )
    fill_triple(
        9,
        [
            ("№ изделия", "IRT26006-01"),
            ("Зафиксированные дефекты", "/"),
            ("Результат контроля", "Годен"),
        ],
    )

    add_line(doc, "Заключение:", bold=True, size=9)
    add_line(
        doc,
        "По результатам капиллярного контроля сверхнормативных дефектов качества поверхности не обнаружено. "
        "Соответствует требованиям стандарта JB/T7030-2014 и технического соглашения P900-2602. Годен.",
        size=8,
    )
    ft = doc.add_table(rows=1, cols=3)
    set_table_borders(ft)
    cell_text(ft.rows[0].cells[0], "Оператор: Лю Цинъюй", size=9)
    cell_text(ft.rows[0].cells[1], "Проверил: Го Юйхуа", size=9)
    cell_text(ft.rows[0].cells[2], "Дата отчёта: 11.09.2026", size=9)
    return save(doc, "11_Kapillyarnyy_kontrol.docx")


# ---------------------------------------------------------------------------
# 12 Dimensions
# ---------------------------------------------------------------------------
def report_12():
    doc = Document()
    setup_page(doc, 1.0)
    add_title(doc, "Протокол контроля размеров", 14)
    add_line(doc, "Заказчик: Ferrum-tandem LTD                              Стр.: 1/1", size=9)

    headers = [
        "№ поковки",
        "Наружный ⌀\nB/Q",
        "Внутренний ⌀\nB/Q",
        "Конусность\nповерхности",
        "Эллиптичность",
        "Высота\n(мм)",
        "Толщина\nстенки (мм)",
        "Шерохо-\nватость",
        "Внешний\nосмотр",
        "Дата / результат\n2026/5/19",
    ]
    specs = [
        "",
        "+2 / Φ1000 -0",
        "+0 / Φ860 -2",
        "≤0.03",
        "≤0.2",
        "638 ± 2",
        "70.0",
        "факт.",
        "результат",
        "результат",
    ]
    data = [
        "IRT26006-01",
        "Φ1001.90 × Φ1001.98",
        "Φ858.50 × Φ858.52",
        "0.02",
        "0.15",
        "639.7",
        "71.9",
        "1.3",
        "Годен",
        "Годен",
    ]

    t = doc.add_table(rows=8, cols=10)
    set_table_borders(t)
    for i, h in enumerate(headers):
        cell_text(t.rows[0].cells[i], h, bold=True, size=6, align=WD_ALIGN_PARAGRAPH.CENTER)
    for i, s in enumerate(specs):
        cell_text(t.rows[1].cells[i], s, size=6, align=WD_ALIGN_PARAGRAPH.CENTER)
    for i, v in enumerate(data):
        cell_text(t.rows[2].cells[i], v, size=6, align=WD_ALIGN_PARAGRAPH.CENTER)
    for r in range(3, 8):
        for c in range(10):
            cell_text(t.rows[r].cells[c], "", size=6)

    add_line(
        doc,
        "Примечание: Продукция по результатам контроля полностью соответствует требованиям. "
        "Выше приведена выборка. Стандарт выборочного контроля: ISO 2859-1:1999, уровень II.",
        size=8,
    )
    ft = doc.add_table(rows=1, cols=2)
    set_table_borders(ft)
    cell_text(ft.rows[0].cells[0], "Проверил:", size=9)
    cell_text(ft.rows[0].cells[1], "Составил:", size=9)
    return save(doc, "12_Kontrol_razmerov.docx")


def main():
    gens = [
        report_01,
        report_02,
        report_03,
        report_04,
        report_05,
        report_06,
        report_07,
        report_08,
        report_09,
        report_10,
        report_11,
        report_12,
    ]
    paths = [g() for g in gens]
    # index
    idx = OUT_DIR / "README.txt"
    lines = ["12 отчётов на русском (без печатей):\n"]
    for p in paths:
        lines.append(f"- {p.name}")
    idx.write_text("\n".join(lines), encoding="utf-8")
    (ART_DIR / "README.txt").write_text("\n".join(lines), encoding="utf-8")
    print("TOTAL", len(paths))


if __name__ == "__main__":
    main()
