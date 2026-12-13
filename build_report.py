# -*- coding: utf-8 -*-
"""Сборка отчёта по кластеризации Dry Bean."""

from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
SUMMARY = json.loads((ROOT / "results" / "summary.json").read_text(encoding="utf-8"))
FIG = ROOT / "figures"
OUT = ROOT / "Отчет_кластеризация.docx"

RU = {
    "Area": "Площадь",
    "Perimeter": "Периметр",
    "MajorAxisLength": "Главная ось",
    "MinorAxisLength": "Малая ось",
    "AspectRatio": "Отношение осей",
    "Eccentricity": "Эксцентриситет",
    "ConvexArea": "Выпуклая площадь",
    "EquivDiameter": "Эквивалентный диаметр",
    "Extent": "Заполненность",
    "Solidity": "Солидность",
    "Roundness": "Округлость",
    "Compactness": "Компактность",
    "ShapeFactor1": "Форм-фактор 1",
    "ShapeFactor2": "Форм-фактор 2",
    "ShapeFactor3": "Форм-фактор 3",
    "ShapeFactor4": "Форм-фактор 4",
}

RU_LONG = {
    "Area": "площадь зерна, пиксели",
    "Perimeter": "длина контура, пиксели",
    "MajorAxisLength": "длина главной оси, пиксели",
    "MinorAxisLength": "длина малой оси, пиксели",
    "AspectRatio": "отношение главной оси к малой",
    "Eccentricity": "эксцентриситет эквивалентного эллипса",
    "ConvexArea": "площадь выпуклой оболочки, пиксели",
    "EquivDiameter": "диаметр круга той же площади, пиксели",
    "Extent": "доля зерна в ограничивающем прямоугольнике",
    "Solidity": "площадь зерна / площадь выпуклой оболочки",
    "Roundness": "округлость, 4πS / P²",
    "Compactness": "эквивалентный диаметр / главная ось",
    "ShapeFactor1": "главная ось / площадь",
    "ShapeFactor2": "показатель формы, связанный с малой осью и площадью",
    "ShapeFactor3": "квадрат компактности",
    "ShapeFactor4": "площадь зерна / площадь эллипса с теми же осями",
}

CLASS_RU = {
    "BOMBAY": "Бомбей",
    "SEKER": "Шекер",
    "HOROZ": "Хороз",
    "CALI": "Кали",
    "BARBUNYA": "Барбунья",
    "DERMASON": "Дермасон",
    "SIRA": "Сира",
}

doc = Document()
fig_no = 0
tab_no = 0


def font(run, size=14, bold=False, italic=False):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)
    rfonts = run._element.rPr.rFonts
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:cs"), "Times New Roman")
    rfonts.set(qn("w:eastAsia"), "Times New Roman")


def num(value, nd=2):
    text = f"{float(value):,.{nd}f}"
    return text.replace(",", " ").replace(".", ",")


def pval(value):
    if value is None:
        return "—"
    if float(value) < 0.001:
        return "< 0,001"
    return num(value, 3)


def bigstat(value):
    value = float(value)
    if abs(value) >= 10000:
        mantissa, exp = f"{value:.2e}".split("e")
        return f"{mantissa.replace('.', ',')}·10^{int(exp)}"
    if abs(value) >= 100:
        return num(value, 1)
    return num(value, 2)


def sci_p(value):
    value = float(value)
    if value == 0.0:
        return "< 10^{-300}"
    if value >= 0.001:
        return num(value, 3)
    mantissa, exp = f"{value:.2e}".split("e")
    return f"{mantissa.replace('.', ',')}·10^{int(exp)}"


def setup_section():
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.different_first_page_header_footer = True
    section.footer.is_linked_to_previous = False
    paragraph = section.footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run()
    font(run, 12)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run2 = paragraph.add_run()
    font(run2, 12)
    run2._r.append(instr)
    run3 = paragraph.add_run()
    font(run3, 12)
    run3._r.append(end)
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(14)
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")


def add_center(text, size=14, bold=False, before=0, after=0, italic=False):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = 1.15
    run = paragraph.add_run(text)
    font(run, size, bold, italic)
    return paragraph


def heading(text):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(16)
    paragraph.paragraph_format.space_after = Pt(8)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run(text)
    font(run, 14, bold=True)
    return paragraph


def subheading(text):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(12)
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run(text)
    font(run, 14, bold=True)
    return paragraph


def body(text):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = paragraph.add_run(text)
    font(run, 14)
    return paragraph


def bullet(text):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.left_indent = Cm(1.25)
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(4)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = paragraph.add_run("– " + text)
    font(run, 14)
    return paragraph


def reference(text):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.left_indent = Cm(1.0)
    paragraph.paragraph_format.first_line_indent = Cm(-1.0)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(4)
    paragraph.paragraph_format.line_spacing = 1.15
    run = paragraph.add_run(text)
    font(run, 14)
    return paragraph


def caption_table(text):
    global tab_no
    tab_no += 1
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(10)
    paragraph.paragraph_format.space_after = Pt(4)
    paragraph.paragraph_format.line_spacing = 1.15
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run(f"Таблица {tab_no} — {text}")
    font(run, 12, italic=True)
    return tab_no


def shade(cell, color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def set_cell(cell, text, bold=False, size=9, align="center"):
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = {
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
    }[align]
    paragraph.paragraph_format.space_before = Pt(1)
    paragraph.paragraph_format.space_after = Pt(1)
    paragraph.paragraph_format.line_spacing = 1.0
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run(str(text))
    font(run, size, bold)


def set_table_width(table, width_cm=16.5):
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    total = str(int(width_cm * 567))
    tblW.set(qn("w:w"), total)
    tblW.set(qn("w:type"), "dxa")
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")
    width_each = str(int(width_cm * 567 / len(table.columns)))
    for row in table.rows:
        for cell in row.cells:
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), width_each)
            tcW.set(qn("w:type"), "dxa")


def add_table(headers, rows, aligns=None, sizes=None, header=True):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.autofit = False
    set_table_width(table)
    header_size = 9 if sizes is None else sizes
    for j, name in enumerate(headers):
        set_cell(table.rows[0].cells[j], name, bold=True, size=header_size)
        if header:
            shade(table.rows[0].cells[j], "D9E2F3")
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            align = "center" if aligns is None else aligns[j]
            size = 9 if sizes is None else sizes
            set_cell(table.rows[i + 1].cells[j], value, size=size, align=align)
    tr = table.rows[0]._tr
    trPr = tr.get_or_add_trPr()
    header_mark = OxmlElement("w:tblHeader")
    header_mark.set(qn("w:val"), "true")
    trPr.append(header_mark)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def add_fig(name, caption, width=16.2):
    global fig_no
    fig_no += 1
    caption = caption[:1].upper() + caption[1:]
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(8)
    paragraph.paragraph_format.space_after = Pt(2)
    run = paragraph.add_run()
    run.add_picture(str(FIG / name), width=Cm(width))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.first_line_indent = Cm(0)
    cap.paragraph_format.space_before = Pt(0)
    cap.paragraph_format.space_after = Pt(8)
    cap.paragraph_format.line_spacing = 1.15
    run = cap.add_run(f"Рисунок {fig_no} — {caption}")
    font(run, 12, italic=True)
    return fig_no


def title_page():
    for _ in range(2):
        add_center("")
    add_center("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ", 14, True)
    add_center("РОССИЙСКОЙ ФЕДЕРАЦИИ", 14, True, after=10)
    add_center("______________________________________________", 14, before=12)
    add_center("(название учебного заведения)", 12, italic=True, after=6)
    add_center("______________________________________________", 14)
    add_center("(кафедра)", 12, italic=True, after=18)
    add_center("РАСЧЁТНО-ГРАФИЧЕСКАЯ РАБОТА", 16, True, before=18)
    add_center("по дисциплине «Методы анализа данных»", 14, before=8)
    add_center("Изучение методов кластеризации", 14, True, before=12)
    add_center(
        "на материале морфологических измерений зёрен фасоли\n(Dry Bean Dataset, UCI)",
        14,
        before=6,
        after=18,
    )
    add_center("Выполнил: студент группы __________", 14, before=24)
    add_center("________________________________", 14, before=4)
    add_center("Проверил: ______________________________", 14, before=12)
    doc.add_page_break()


def main():
    s = SUMMARY
    setup_section()
    title_page()

    heading("2. Цель работы")
    body(
        "Цель работы — изучить методы кластеризации: подготовить массив данных, "
        "оценить его распределение и структуру, построить два решения методами из "
        "разных групп, сравнить качество и интерпретировать полученные группы."
    )
    body(
        "Расчёты выполнены в Python 3.11 с библиотеками pandas, NumPy, scikit-learn, "
        "SciPy, matplotlib и seaborn. Уровень значимости во всех проверках α = 0,05."
    )

    heading("3. Описание исходных данных")
    body(
        "Использован набор Dry Bean Dataset из репозитория UCI Machine Learning Repository "
        "(идентификатор 602). Это измерения 13 611 зёрен семи зарегистрированных сортов фасоли. "
        "Снимки получены камерой, после сегментации для каждого зерна посчитаны 16 числовых "
        "признаков формы и размера. Источник данных: Koklu M., Ozkan I. A. Multiclass "
        "classification of dry beans using computer vision and machine learning techniques // "
        "Computers and Electronics in Agriculture. 2020. Vol. 174. 105507; "
        "архив UCI: https://archive.ics.uci.edu/dataset/602/dry+bean+dataset."
    )
    body(
        "В описании UCI задача помечена как классификация: есть метка сорта Class. "
        "В этой работе решается кластеризация. Метка сорта не подаётся в алгоритмы, "
        "не участвует в отборе признаков и не используется при выборе числа групп. "
        "Она нужна только в конце, как внешняя проверка: насколько найденные группы "
        "совпали с известными сортами."
    )
    body(
        f"В исходном файле {s['n_raw']} строк и 16 признаков, пропущенных значений нет. "
        f"Обнаружено {s['n_duplicates_removed']} полностью повторяющихся строк. "
        f"Они удалены, чтобы одна и та же точка не получала лишний вес. "
        f"Дальше везде n = {s['n']}."
    )
    caption_table("Признаки исходного массива")
    feature_rows = [(RU[name], "числовой", RU_LONG[name]) for name in s["features_raw"]]
    feature_rows.append(("Class", "категориальный, метка", "сорт зерна, в кластеризацию не входит"))
    add_table(
        ["Признак", "Тип", "Содержание"],
        feature_rows,
        aligns=["left", "left", "left"],
    )
    body(
        "Форм-фактор 1 по данным файла совпадает с отношением длины главной оси к площади. "
        "Форм-фактор 3 совпадает с квадратом компактности. Форм-фактор 4 совпадает с "
        "отношением площади зерна к площади эллипса с теми же осями. Форм-фактор 2 "
        "оставлен как отдельный показатель формы: простому отношению малой оси к площади "
        "он не равен, поэтому такой формулой не подменяется."
    )
    body(
        "Семь сортов представлены неравномерно. Это описание метки, а не признак модели."
    )
    caption_table("Распределение метки сорта")
    class_rows = []
    for row in s["classes"]:
        class_rows.append(
            [
                row["class"],
                CLASS_RU.get(row["class"], row["class"]),
                str(row["n"]),
                num(100 * row["share"], 1) + " %",
            ]
        )
    add_table(["Код сорта", "Название", "Число зёрен", "Доля"], class_rows)

    heading("4. Результаты дескриптивного анализа")
    subheading("4.1. Описательные статистики")
    body(
        "Для каждого признака посчитаны среднее, стандартное отклонение, минимум, "
        "медиана, максимум, асимметрия и эксцесс. Эксцесс приведён как избыточный: "
        "у нормального закона он равен нулю. Асимметрия тоже равна нулю у симметричного закона."
    )
    caption_table("Описательные статистики исходных признаков")
    desc_rows = []
    for row in s["descriptive"]:
        desc_rows.append(
            [
                RU[row["feature"]],
                num(row["mean"], 2 if abs(row["mean"]) < 100 else 1),
                num(row["std"], 2 if abs(row["std"]) < 100 else 1),
                num(row["min"], 2 if abs(row["min"]) < 100 else 1),
                num(row["median"], 2 if abs(row["median"]) < 100 else 1),
                num(row["max"], 2 if abs(row["max"]) < 100 else 1),
                num(row["skew"], 2),
                num(row["kurtosis_excess"], 2),
            ]
        )
    add_table(
        ["Признак", "Среднее", "Ст. откл.", "Мин.", "Медиана", "Макс.", "Асимм.", "Эксцесс"],
        desc_rows,
        sizes=8,
    )
    area = next(row for row in s["descriptive"] if row["feature"] == "Area")
    comp = next(row for row in s["descriptive"] if row["feature"] == "Compactness")
    body(
        f"Признаки живут в разных масштабах. Площадь имеет среднее {num(area['mean'], 0)} пикселей "
        f"и стандартное отклонение {num(area['std'], 0)}. Солидность, округлость, компактность "
        f"и эксцентриситет лежат около единицы. Из-за этого евклидово расстояние без "
        f"стандартизации почти целиком определяется площадью."
    )
    body(
        f"Площадь сильно скошена вправо: асимметрия {num(area['skew'], 2)}, эксцесс {num(area['kurtosis_excess'], 2)}. "
        f"Медиана площади {num(area['median'], 0)} заметно меньше среднего {num(area['mean'], 0)}, "
        f"максимум {num(area['max'], 0)} уходит далеко вправо. Так выглядит немногочисленная группа "
        f"очень крупных зёрен, а не сбой измерения. Компактность, наоборот, почти симметрична: "
        f"асимметрия {num(comp['skew'], 2)}, эксцесс {num(comp['kurtosis_excess'], 2)}."
    )
    bins = s["sturges_bins"]
    body(
        f"Гистограммы построены по правилу Стерджесса. Число интервалов "
        f"k = round(1 + 3,322·lg n). При n = {s['n']} получается k = {bins}. "
        f"На гистограммах площади, периметра и осей виден длинный правый хвост. "
        f"У показателей формы распределение компактнее, но колокол нормального закона "
        f"не воспроизводится."
    )
    add_fig("01_histograms.png", "гистограммы признаков, 15 интервалов по правилу Стерджесса", 16.2)
    subheading("4.2. Проверка согласованности с нормальным распределением")
    body(
        "Нулевая гипотеза H₀: выборка извлечена из нормально распределённой генеральной "
        "совокупности. Уровень значимости α = 0,05. Проверка выполнена по всей выборке "
        f"n = {s['n']} двумя критериями. Критерий Шапиро–Уилка оценивает согласие "
        "эмпирического распределения с нормальным по статистике W: чем ближе W к единице, "
        "тем ближе форма к нормальной. Критерий Д’Агостино–Пирсона K² построен по "
        "выборочным асимметрии и эксцессу и прямо отвечает на вопрос, отличаются ли "
        "эти моменты от нормальных."
    )
    caption_table("Проверка нормальности: Шапиро–Уилк и Д’Агостино–Пирсон")
    norm_sorted = sorted(s["normality"], key=lambda row: row["shapiro_w_full"], reverse=True)
    norm_rows = []
    for row in norm_sorted:
        norm_rows.append(
            [
                RU[row["feature"]],
                num(row["shapiro_w_full"], 4),
                sci_p(row["shapiro_p_full"]),
                sci_p(row["dagostino_p"]),
            ]
        )
    add_table(
        ["Признак", "W", "p (Шапиро)", "p (Д’Агостино–Пирсон)"],
        norm_rows,
        sizes=9,
    )
    closest = norm_sorted[0]
    shapiro_ok = [row for row in norm_sorted if row["normal_shapiro_full"]]
    dagostino_ok = [row for row in norm_sorted if row["normal_dagostino"]]
    body(
        "Гипотеза о нормальности отвергается для всех 16 признаков. "
        f"По Шапиро–Уилку наибольшее W = {num(closest['shapiro_w_full'], 4)} "
        f"у признака «{RU[closest['feature']]}», но и его p-значение равно "
        f"{sci_p(closest['shapiro_p_full'])}. "
        f"По Д’Агостино–Пирсону наибольшее p-значение у того же признака: "
        f"{sci_p(closest['dagostino_p'])}. "
        + (
            "Оба критерия оставляют нулевую гипотезу хотя бы для одного признака. "
            if shapiro_ok or dagostino_ok
            else "Ни один критерий не оставляет нулевую гипотезу ни для одного признака. "
        )
        + "Даже наиболее симметричные показатели формы отклоняются от нормального закона "
        "на хвостах, что видно на квантильных диаграммах. Следовательно, метод, "
        "который опирается на нормальность компонент (EM-алгоритм для гауссовой смеси), "
        "здесь применять некорректно."
    )
    add_fig("02_qq.png", "квантильные диаграммы признаков относительно нормального закона", 16.2)
    body(
        "На квантильных диаграммах площадь, периметр и длины осей систематически уходят "
        "от прямой на правом конце. У солидности хвост, наоборот, левый: есть зёрна с "
        "неровным контуром. Это подтверждает таблицу, а не добавляет другой вывод."
    )
    subheading("4.3. Анализ выбросов")
    out = s["outliers"]
    worst = out["by_class"][0]
    body(
        "Выброс определён по правилу Тьюки: значение лежит вне интервала "
        "[Q1 − 1,5·IQR; Q3 + 1,5·IQR]. Объект считается выбросным, если он выходит "
        f"за этот интервал хотя бы по одному из 16 признаков. Таких объектов "
        f"{out['n_any']} ({num(100 * out['share_any'], 1)} %). Доля сильно зависит от сорта."
    )
    caption_table("Доля объектов с выбросами по сортам")
    out_rows = []
    for row in out["by_class"]:
        out_rows.append(
            [
                CLASS_RU.get(row["class"], row["class"]),
                str(row["n"]),
                num(100 * row["share_clean"], 1),
                num(100 * row["share_outlier"], 1),
            ]
        )
    add_table(["Сорт", "n", "Без выбросов, %", "С выбросами, %"], out_rows)
    body(
        f"У сорта {CLASS_RU.get(worst['class'], worst['class'])} выбросными оказываются "
        f"{num(100 * worst['share_outlier'], 1)} % зёрен: это крупные бобы, а не сбои измерения. "
        "У Дермасона и Сиры доля выбросов около 2 %. Объекты не удаляются. "
        f"Исключение {num(100 * out['share_any'], 1)} % выборки убрало бы целиком отдельную "
        "группу и исказило бы кластерную структуру. На рисунке ниже хвосты видны одновременно, "
        "потому что все признаки приведены к одной шкале."
    )
    add_fig("03_boxplots.png", "разброс признаков после приведения к z-шкале", 16.0)

    subheading("4.4. Корреляционный анализ")
    body(
        "Распределения ненормальны и содержат выбросы, поэтому связь признаков оценена "
        "двумя коэффициентами. Коэффициент Пирсона измеряет линейную связь. "
        "Ранговый коэффициент Спирмена устойчивее к выбросам и ловит любую монотонную "
        f"зависимость. Пары с сильной связью — те, у которых модуль хотя бы одного "
        f"коэффициента не меньше {num(s['corr_pair_threshold'], 2)}. "
        f"Таких пар {s['corr_pairs_total']}; в таблице приведены "
        f"{len(s['corr_pairs'])} с наибольшим модулем коэффициента Спирмена."
    )
    add_fig("04_corr_full.png", "корреляции 16 исходных признаков: Пирсон и Спирмен", 16.2)
    caption_table(
        f"Пары признаков с сильной связью (|r| ≥ {num(s['corr_pair_threshold'], 2)}; "
        f"{len(s['corr_pairs'])} из {s['corr_pairs_total']})"
    )
    pair_rows = [
        [
            RU[row["feature_1"]],
            RU[row["feature_2"]],
            num(row["pearson"], 3),
            num(row["spearman"], 3),
        ]
        for row in s["corr_pairs"]
    ]
    add_table(["Признак 1", "Признак 2", "r Пирсона", "r Спирмена"], pair_rows, sizes=9)
    body(
        "Условие независимости признаков не выполняется. Площадь, периметр, длины осей, "
        "выпуклая площадь и эквивалентный диаметр образуют одну группу размера: "
        "коэффициенты Спирмена здесь 0,95–1,00, а у площади и выпуклой площади связь "
        "практически функциональная. Компактность, эксцентриситет, отношение осей и "
        "форм-фактор 3 тоже повторяют друг друга, вплоть до |r_s| = 1. Если оставить "
        "все эти признаки, евклидово расстояние несколько раз посчитает один и тот же размер "
        "или одну и ту же вытянутость. Избыточность нужно убрать до кластеризации."
    )

    subheading("4.5. Дисперсионный анализ влияния признаков")
    body(
        "Для каждого признака проверена гипотеза о равенстве средних в семи сортах "
        "(однофакторный дисперсионный анализ). Метка сорта здесь только внешняя: "
        "в расстояние кластеризации она не входит. Однородность дисперсий проверена "
        "критерием Ливиня. Поскольку и нормальность, и однородность дисперсий нарушены, "
        "вывод продублирован критерием Краскела–Уоллиса. Сила влияния — коэффициент η², "
        "доля общей дисперсии признака, объясняемая сортом: "
        "η² = SS_межгр / SS_общ. Ориентиры Коэна: около 0,01 — слабый эффект, "
        "0,06 — средний, 0,14 — сильный."
    )
    caption_table("Дисперсионный анализ признаков по сортам, по убыванию η²")
    anova_rows = []
    for row in s["anova"]:
        anova_rows.append(
            [
                RU[row["feature"]],
                sci_p(row["levene_p"]),
                num(row["F"], 0),
                num(row["H"], 0),
                sci_p(row["kruskal_p"]),
                num(row["eta2"], 3),
                row["effect"],
            ]
        )
    add_table(
        ["Признак", "p (Ливинь)", "F", "H", "p (Краскел)", "η²", "Эффект"],
        anova_rows,
        sizes=8,
    )
    top_anova = s["anova"][0]
    weak_anova = s["anova"][-1]
    body(
        f"Нулевая гипотеза отвергается для всех 16 признаков и критерием Фишера, "
        f"и критерием Краскела–Уоллиса: все p-значения меньше 0,001. "
        f"Эффект сильный у каждого признака. Наибольшее η² = {num(top_anova['eta2'], 3)} "
        f"у признака «{RU[top_anova['feature']]}»; наименьшее, {num(weak_anova['eta2'], 3)}, "
        f"у признака «{RU[weak_anova['feature']]}», и оно всё ещё выше порога сильного эффекта. "
        "Одинаково большие η² у площади, выпуклой площади и эквивалентного диаметра "
        "не означают три независимых источника различия: это один и тот же размер, "
        "посчитанный трижды. Поэтому в отбор ниже идёт не максимальный η², а удаление дублей. "
        "Сорт связан с геометрией зерна, но семь сортов из этой связи ещё не следуют: "
        "сильный эффект может давать и деление на три морфологические группы."
    )

    subheading("4.6. Отбор признаков")
    body(
        "Перед кластеризацией проверена избыточность признаков. Площадь, периметр, "
        "длина осей, выпуклая площадь и эквивалентный диаметр описывают в основном размер. "
        "Если оставить их все, евклидово расстояние несколько раз посчитает одно и то же. "
        "Правило отбора: признаки просматриваются от более понятных к производным; "
        f"очередной признак удаляется, если его модуль корреляции Пирсона с уже оставленным "
        f"не меньше {num(s['corr_threshold'], 2)}."
    )
    caption_table("Признаки, исключённые из-за сильной линейной связи")
    drop_rows = [
        [RU[row["feature"]], RU[row["partner"]], num(row["abs_corr"], 3)]
        for row in s["dropped"]
    ]
    add_table(["Исключён", "С чем связан", "|r|"], drop_rows)
    kept_names = ", ".join(RU[name] for name in s["kept"])
    body(
        f"После отбора осталось {len(s['kept'])} признаков: {kept_names}. "
        "Площадь представляет размер. Компактность оставлена вместо эксцентриситета, "
        "отношения осей и форм-фактора 3: с ними модуль корреляции был от 0,970 до 0,999. "
        "Округлость, заполненность, солидность и форм-факторы 1, 2 и 4 добавляют форму "
        "и не повторяют площадь на выбранном пороге. Между оставшимися признаками "
        "сильных дублей уже нет."
    )
    caption_table("Отобранные признаки: VIF, сила связи с сортом и асимметрия")
    profile_rows = [
        [
            RU[row["feature"]],
            num(row["vif"], 3),
            num(row["eta2"], 3),
            num(row["skew"], 3),
        ]
        for row in s["selected_profile"]
    ]
    add_table(["Признак", "VIF", "η²", "Асимметрия"], profile_rows)
    max_vif = max(s["selected_profile"], key=lambda row: row["vif"])
    high_vif = [row for row in s["selected_profile"] if row["vif"] >= 10]
    if not high_vif:
        vif_note = (
            "Все восемь значений меньше 10: среди оставшихся признаков сильной мультиколлинеарности нет."
        )
    else:
        high_names = ", ".join(
            f"«{RU[row['feature']]}» (VIF = {num(row['vif'], 1)})" for row in high_vif
        )
        vif_note = (
            f"Выше обычного порога 10 остаются {high_names}. "
            "Эти признаки всё ещё линейно связаны с остальными, хотя парная корреляция "
            "с уже отобранными была ниже порога 0,90. Они оставлены: правило отбора смотрело "
            "на парные коэффициенты, а не на VIF. Площадь при этом не дублируется, "
            f"её VIF равен {num(next(row['vif'] for row in s['selected_profile'] if row['feature'] == 'Area'), 2)}."
        )
    body(
        "Коэффициент инфляции дисперсии посчитан по отобранным признакам: "
        "VIF = 1 / (1 − R²), где R² — коэффициент детерминации регрессии признака на остальные семь. "
        "η² взят из дисперсионного анализа по сорту и показывает, насколько признак связан с меткой; "
        "в расстояние кластеризации метка по-прежнему не входит. Асимметрия — по исходной шкале. "
        f"Наибольший VIF = {num(max_vif['vif'], 3)} у признака «{RU[max_vif['feature']]}». "
        + vif_note
    )
    add_fig("05_corr_selected.png", "корреляции восьми признаков, оставленных для кластеризации", 15.2)
    subheading("4.7. Стандартизация")
    body(
        "Оставшиеся признаки стандартизованы. Для каждого вычитается его среднее и результат "
        "делится на его стандартное отклонение. После этого у каждого признака среднее равно нулю "
        "и разброс равен единице, поэтому площадь больше не подавляет округлость только из-за "
        "единиц измерения. Центры кластеров ниже приведены и в этой шкале, и в исходных единицах: "
        "в исходных единицах их можно прочитать как размер и форму зерна."
    )
    caption_table("Средние и стандартные отклонения, использованные при стандартизации")
    scale_rows = [
        [RU[row["feature"]], num(row["mean"], 4 if abs(row["mean"]) < 10 else 1), num(row["std"], 4 if row["std"] < 10 else 1)]
        for row in s["scaler"]
    ]
    add_table(["Признак", "Среднее", "Ст. откл."], scale_rows)
    body(
        "Отбор и стандартизация сделаны до построения кластеров и без метки сорта. "
        "Дальнейшие диаграммы рассеивания и оба алгоритма используют именно эти восемь z-признаков."
    )

    heading("5. Диаграммы рассеивания")
    body(
        "Составная диаграмма построена по случайным 700 зернам, иначе 13 тысяч точек "
        "слипаются в одно пятно. На диагонали — гистограммы, вне диагонали — попарные "
        "диаграммы. Уже здесь видно, что семь отдельных шаров данные не образуют. "
        "Площадь тянет облако в длинный хвост. Округлость и компактность связаны: "
        "более круглые зёрна в среднем и более компактны, но облако широкое."
    )
    add_fig(
        "06_scatter_matrix.png",
        "составная диаграмма рассеивания восьми отобранных признаков, 700 случайных зёрен",
        16.2,
    )
    body(
        "Категориальных признаков среди отобранных переменных нет, поэтому группировка "
        "для категоризованной диаграммы взята из самой площади: три равные по числу зёрен "
        "группы — малая, средняя и большая площадь. Оси — округлость и компактность."
    )
    add_fig(
        "09_categorized_scatter.png",
        "категоризованная диаграмма: округлость и компактность по терциям площади",
        16.2,
    )
    body(
        "У зёрен малой площади облако узкое и сдвинуто к высокой округлости и высокой "
        "компактности. У зёрен большой площади облако уходит влево, к меньшей округлости, "
        "и внутри него намечаются две плотности: более вытянутая и более круглая. "
        "Средняя группа занимает промежуток и перекрывает обе. Это не семь сортов, "
        "а два или три сгустка, которые соприкасаются."
    )
    pca = s["pca_variance_ratio"]
    body(
        f"Чтобы увидеть все восемь признаков сразу, построена проекция на главные компоненты. "
        f"Первая компонента собирает {num(100 * pca[0], 1)} % дисперсии, вторая — "
        f"{num(100 * pca[1], 1)} %, вместе {num(100 * (pca[0] + pca[1]), 1)} %. "
        f"Этого достаточно, чтобы судить о форме облака, но не чтобы заменить сами признаки: "
        f"кластеризация дальше считается в восьми измерениях, а не на картинке."
    )
    add_fig("07_pca.png", "проекция стандартизованных признаков на две главные компоненты", 15.2)
    add_fig("08_pca_loadings.png", "нагрузки признаков на первые две главные компоненты", 15.5)
    body(
        "Первая компонента — это в основном форма. В положительную сторону её тянут "
        "форм-фактор 2, округлость и компактность, в отрицательную — площадь. "
        "Вторая компонента сильнее связана с форм-фактором 1 и площадью: по ней отделяется "
        "хвост крупных зёрен. На плоскости видно основное плотное облако справа, более "
        "рыхлую левую часть и небольшую группу точек внизу, оторванную от основного облака."
    )

    heading("6. Интерпретация результатов: число кластеров и форма")
    body(
        "По диаграммам кластерная структура сгустковая, с перекрытием. Ленты, кольца "
        "и вложенные контуры не видны. Точки образуют одно большое облако, которое "
        "распадается на более плотную правую часть и более рыхлую левую, плюс маленький "
        "сгусток, отделённый по второй компоненте."
    )
    body(
        "Отсюда предварительная оценка числа групп — две или три, а не семь. "
        "Две группы получились бы, если резать только плотную и рыхлую части облака. "
        "Три группы нужны, если маленькому нижнему сгустку давать собственный центр: "
        "на категоризованной диаграмме крупные зёрна и так не выглядят однородными. "
        "Семь сортов на этих осях отдельными шарами не стоят. Соседние сорта близки по форме, "
        "поэтому метка сорта и геометрическая группа — разные вещи. Это ожидание проверяется "
        "метриками в разделах 8 и 11, а не подгоняется под число сортов."
    )
    body(
        "Перекрытие означает, что граница между двумя большими группами будет мягкой. "
        "Маленький сгусток, напротив, должен отделиться уверенно. Размеры групп заведомо "
        "разные: оторванная группа занимает малую долю точек. Методы, которые ищут "
        "шары сравнимого объёма, для такой структуры применимы, но условие равных кластеров "
        "выполнено лишь отчасти. Это ограничение учитывается при сравнении решений."
    )

    heading("7. Обоснование выбора методов кластеризации")
    body(
        "Условия задачи проверены по данным, а не по названию алгоритма."
    )
    body(
        f"Пропусков нет, после удаления повторов n = {s['n']}. Этого достаточно и для "
        "k-средних, и для иерархического метода. Дендрограмму и иерархическое разбиение "
        "строили по случайной подвыборке 2 000 зёрен: дерево на всех 13 543 строках "
        "нельзя прочитать, а шаг Уорда квадратичен по числу объектов. Подвыборка взята "
        "простым случайным отбором с начальным значением 42, без стратификации по сорту, "
        "чтобы метка не влияла даже на состав окна."
    )
    body(
        "Все рабочие признаки числовые. Категориальных и порядковых переменных в матрице "
        "расстояний нет, поэтому специальная мера для смешанных данных не нужна. "
        "Используется евклидово расстояние. Метод k-prototypes и расстояние Говера "
        "оставлены за рамками работы: они нужны, когда часть признаков категориальная."
    )
    body(
        "Нормальность всех признаков отвергнута в п. 4.2. Модельный метод EM в виде "
        "гауссовой смеси как раз предполагает нормальные компоненты. При таком скосе "
        "площади это условие не выполнено, поэтому EM не выбран."
    )
    body(
        "DBSCAN относится к плотностной группе и тоже мог бы быть вторым методом. "
        "На этих данных он неудобен: две большие группы имеют похожую плотность и "
        "соприкасаются, так что алгоритм легко сливает их в одну область, а редкие крупные "
        "зёрна может пометить как шум. Для отчёта важнее пара, у которой есть общее k "
        "и прямое сравнение центров."
    )
    body(
        "По рисункам группы не слишком вытянуты, но заметно различаются по объёму: "
        "один сгусток маленький и плотный, два других большие и соприкасаются. "
        "Оба выбранных ниже метода это выдерживают лишь отчасти. Ограничение не прячется: "
        "оно видно в силуэтах отдельных кластеров и в том, что два решения совпадают не полностью."
    )
    body(
        "Выбраны два метода из разных групп. Оба работают с числовыми стандартизованными "
        "признаками и евклидовым расстоянием и не требуют нормальности координат."
    )
    subheading("7.1. Метод k-средних")
    scale = s["scale_effect"]
    body(
        "Метод k-средних — итеративный метод разбиения. Он относит каждый объект к ближайшему "
        "центру и пересчитывает центры, пока не перестанет уменьшаться внутрикластерная "
        "сумма квадратов евклидовых расстояний. Число кластеров задаётся заранее и выбирается "
        "по силуэту и индексам в разделе 8. Метод уместен здесь, потому что признаки количественные, "
        "после отбора дублей мультиколлинеарность снята, а ожидаемые сгущения выпуклые. "
        "Центры можно прочитать как типичный размер и форму зерна и отнести к ним новое зерно."
    )
    body(
        "Маргинальная нормальность методу не нужна. Нужна сопоставимая шкала. "
        f"Тот же алгоритм с тем же k на восьми признаках без стандартизации даёт другое "
        f"разбиение: скорректированный индекс Рэнда с решением на z-шкале равен "
        f"{num(scale['ari_with_standardized'], 3)}. Силуэт этого нестандартизованного "
        f"разбиения, посчитанный уже в z-шкале, равен {num(scale['silhouette_raw_solution_in_z'], 3)} "
        f"против {num(scale['silhouette_standardized'], 3)} у решения на стандартизованных данных. "
        "Без масштаба расстояние занято площадью."
    )
    subheading("7.2. Иерархический метод Уорда")
    body(
        "Второй метод — иерархический агломеративный, со связью Уорда. На каждом шаге "
        "объединяются те два кластера, слияние которых меньше всего увеличивает ту же "
        "внутрикластерную сумму квадратов. Число групп заранее не зашито в алгоритм: "
        "его видно по скачкам дендрограммы, а для сравнения с k-средних дерево обрезается "
        "на те же три кластера. Это другая группа методов, хотя критерий близок: "
        "k-средних двигает центры, Уорд строит дерево и не пересматривает уже сделанные слияния."
    )
    body(
        "На всех 13 543 зёрнах дендрограмму нельзя прочитать, а матрица попарных расстояний "
        "для связи Уорда тяжёлая. Поэтому иерархическое решение построено на случайных "
        "2 000 зёрнах. Подвыборка без стратификации по сорту, начальное значение 42. "
        "Евклидова мера после стандартизации здесь достаточна: категориальных признаков нет, "
        "мера Говера не нужна. Нормальность координат методу Уорда тоже не требуется."
    )

    heading("8. Параметры выбранных методов")
    k = s["k"]
    body(
        f"Число групп для обоих методов одно и то же: k = {k}. Его не взяли равным семи "
        "только потому, что сортов семь. Сначала по рисункам ожидались две или три группы. "
        "Затем для k от 2 до 10 на всех 13 543 зернах построены решения k-средних и "
        "посчитаны внутренние показатели. Средний силуэт для каждого k оценен на одной "
        f"и той же случайной подвыборке {s['silhouette_sample_n']} зёрен, чтобы кривые "
        "сравнивались на одних точках. Индексы Дэвиса–Болдина и Калински–Харабаша "
        "посчитаны на полной выборке."
    )
    caption_table("Показатели k-средних при числе кластеров от 2 до 10")
    scan_rows = []
    for row in s["k_scan"]:
        mark = " ←" if row["k"] == k else ""
        scan_rows.append(
            [
                str(row["k"]) + mark,
                num(row["inertia"], 0),
                num(row["silhouette"], 3),
                num(row["davies_bouldin"], 3),
                num(row["calinski_harabasz"], 0),
                num(row["ari"], 3),
            ]
        )
    add_table(
        ["k", "Сумма квадратов", "Силуэт", "Дэвис–Болдин", "Калински–Харабаш", "ARI"],
        scan_rows,
    )
    add_fig(
        "21_elbow.png",
        "диаграмма локтя k-средних: сумма квадратов, хорда между концами кривой и точка наибольшей кривизны",
        15.2,
    )
    best = max(s["k_scan"], key=lambda row: row["silhouette"])
    row2 = next(row for row in s["k_scan"] if row["k"] == 2)
    row3 = next(row for row in s["k_scan"] if row["k"] == 3)
    row7 = next(row for row in s["k_scan"] if row["k"] == 7)
    body(
        f"Максимум среднего силуэта равен {num(best['silhouette'], 3)} и достигается при k = {best['k']}. "
        f"При k = 2 силуэт {num(row2['silhouette'], 3)}, разница небольшая. "
        f"Индекс Дэвиса–Болдина лучше всего тоже при k = 3: {num(row3['davies_bouldin'], 3)} "
        f"(чем меньше, тем лучше). Индекс Калински–Харабаша максимален при k = 2 "
        f"({num(row2['calinski_harabasz'], 0)}) и при k = 3 остаётся вторым "
        f"({num(row3['calinski_harabasz'], 0)}). Излом суммы квадратов формально попадает "
        f"около k = {s['k_selection']['knee_k']}: на диаграмме локтя это точка, дальше всего "
        f"отстоящая от хорды между концами кривой. Выраженного излома нет, спад плавный, "
        f"а силуэт в этой точке уже хуже. При k = 7, по числу сортов, силуэт только "
        f"{num(row7['silhouette'], 3)}, индекс Дэвиса–Болдина {num(row7['davies_bouldin'], 3)}. "
        "Семь геометрических кластеров данные не поддерживают. Итог: k = 3. "
        "Остальные графики этой таблицы разобраны в разделе 11."
    )
    ari_best = max(s["k_scan"], key=lambda row: row["ari"])
    body(
        "Столбец ARI — скорректированный индекс Рэнда, согласие разбиения с меткой сорта. "
        "Он не участвовал в выборе k: сорт в алгоритм не подавался и нужен только как внешняя сверка. "
        f"При k = 3 ARI равен {num(row3['ari'], 3)}. "
        f"Наибольшее значение на сетке — {num(ari_best['ari'], 3)} при k = {ari_best['k']}. "
        "Больший ARI при большем числе групп означает более мелкое совпадение с каталогом сортов, "
        "а не более удачное геометрическое разбиение."
    )
    body("Остальные параметры зафиксированы и одинаково осмыслены для сравнения.")
    caption_table("Параметры двух методов")
    add_table(
        ["Параметр", "k-средних", "Иерархический метод"],
        [
            ["Группа методов", "разбиение", "иерархические"],
            ["Число кластеров", "3", "3, обрезка дерева"],
            ["Расстояние", "евклидово", "евклидово, связь Уорда"],
            ["Данные", f"все {s['n']} зёрен, 8 z-признаков", "случайные 2 000 зёрен, те же признаки"],
            ["Инициализация", "k-means++, n_init = 10", "слияние снизу вверх"],
            ["Число итераций", "не более 300", "—"],
            ["Начальное значение", "42", "42, отбор подвыборки"],
            ["Метка сорта", "не используется", "не используется"],
        ],
        aligns=["left", "left", "left"],
    )
    body(
        "Связь Уорда на каждом шаге объединяет те две группы, слияние которых меньше "
        "всего увеличивает внутрикластерную сумму квадратов. Обрезка по maxclust оставляет "
        "три ветви. Номера кластеров Уорда затем сопоставлены с номерами k-средних "
        "по наибольшему пересечению составов, чтобы кластер 1 в обоих решениях означал "
        "одну и ту же содержательную группу. На сравнение индексов Рэнда номера не влияют."
    )

    heading("9. Оценка адекватности, описание кластеров и значимость признаков")
    body(
        "Качество смотрится в том пространстве, где считались кластеры, то есть по восьми "
        "стандартизованным признакам. Компактность кластера — среднее евклидово расстояние "
        "от его точек до центра. Расстояние между кластерами — евклидово расстояние между "
        "центрами. Силуэт точки равен (b − a) / max(a, b), где a — среднее расстояние до "
        "точек своего кластера, b — до точек ближайшего чужого. Средний силуэт меняется "
        "от −1 до 1, больше — лучше. Индекс Дэвиса–Болдина усредняет худшие отношения "
        "компактности к разделению, меньше — лучше. Индекс Калински–Харабаша сравнивает "
        "разброс между центрами с разбросом внутри кластеров, больше — лучше."
    )
    q = s["km_quality"]
    qs = s["km_sub_quality"]
    qh = s["hier_quality"]
    body(
        f"Решение k-средних на полной выборке: средний силуэт {num(q['silhouette'], 3)} "
        f"(оценка по {s['silhouette_sample_n']} зернам), индекс Дэвиса–Болдина "
        f"{num(q['davies_bouldin'], 3)}, индекс Калински–Харабаша {num(q['calinski_harabasz'], 0)}. "
        f"Средняя компактность {num(q['mean_compactness'], 2)}. "
        f"Среднее расстояние между центрами {num(q['mean_centroid_distance'], 2)}, "
        f"минимальное — {num(q['min_centroid_distance'], 2)}. "
        "Силуэт около 0,37 — умеренный. Для перекрывающихся групп это ожидаемо: "
        "часть точек лежит у границы и тянет среднее вниз. Решение не случайное, "
        "но и не набор из трёх изолированных шаров."
    )
    body(
        "Чтобы сравнение двух методов было честным, оба разбиения оценены на одних и тех же "
        "2 000 зернах. Силуэт на этой подвыборке посчитан по всем её точкам."
    )
    caption_table("Внутренние показатели двух решений на одной подвыборке из 2 000 зёрен")
    add_table(
        ["Показатель", "k-средних", "Уорд", "Как читать"],
        [
            ["Средний силуэт", num(qs["silhouette"], 3), num(qh["silhouette"], 3), "больше лучше"],
            ["Дэвис–Болдин", num(qs["davies_bouldin"], 3), num(qh["davies_bouldin"], 3), "меньше лучше"],
            ["Калински–Харабаш", num(qs["calinski_harabasz"], 0), num(qh["calinski_harabasz"], 0), "больше лучше"],
            ["Средняя компактность", num(qs["mean_compactness"], 2), num(qh["mean_compactness"], 2), "меньше плотнее"],
            ["Мин. расстояние центров", num(qs["min_centroid_distance"], 2), num(qh["min_centroid_distance"], 2), "больше дальше"],
            ["Среднее расстояние центров", num(qs["mean_centroid_distance"], 2), num(qh["mean_centroid_distance"], 2), "больше дальше"],
        ],
        aligns=["left", "center", "center", "left"],
    )
    body(
        "На общей подвыборке k-средних немного плотнее: силуэт выше, индекс Дэвиса–Болдина "
        "ниже, индекс Калински–Харабаша выше, среднее расстояние до центра меньше. "
        "Разрыв небольшой. Минимальное расстояние между центрами почти одинаковое: "
        "оба метода видят одну и ту же близкую пару групп."
    )
    sil_panels = list(s["silhouette_diagrams"].values())
    km_panel, ward_panel = sil_panels
    add_fig(
        "19_silhouette.png",
        "силуэтные диаграммы: слева k-средних на 3 000 зёрнах, справа метод Уорда на 2 000 зёрнах; "
        "пунктир — средний силуэт",
        16.2,
    )
    body(
        f"На силуэтной диаграмме объекты каждого кластера упорядочены по возрастанию силуэта. "
        f"Пунктир — среднее. У k-средних на 3 000 зёрнах оно равно {num(km_panel['mean'], 3)}, "
        f"доля объектов с отрицательным силуэтом {num(100 * km_panel['negative_share'], 1)} %. "
        f"У метода Уорда на 2 000 зёрнах среднее {num(ward_panel['mean'], 3)}, "
        f"отрицательных силуэтов {num(100 * ward_panel['negative_share'], 1)} %. "
        "Отрицательный силуэт значит, что зерно ближе к чужому кластеру, чем к своему: "
        "такие точки сидят на границе кластеров 2 и 3. У кластера 1 полоса узкая, "
        "потому что группа маленькая, но сами силуэты высокие: крупные зёрна отделены. "
        "У двух больших кластеров много значений около нуля, облака соприкасаются."
    )
    add_fig(
        "10_dendrogram.png",
        "дендрограмма Уорда по 2 000 зёрен, показаны последние 20 слияний",
        16.2,
    )
    body(
        "На дендрограмме три цвета соответствуют трём группам. Левая ветвь собрана из "
        "1 200 зёрен, правая красная — из 724, маленькая зелёная — из 76. "
        "76 зёрен — это ровно объём кластера крупных зёрен в этой подвыборке. "
        "Самое верхнее слияние соединяет левую ветвь с остальными и заметно выше "
        "следующего крупного слияния. Значит, для Уорда первый разрез, на два кластера, "
        "отделяет многочисленную группу, а маленькая группа крупных зёрен получает "
        "собственную ветвь уже на шаге трёх кластеров. Это согласуется с тем, что "
        "k = 2 и k = 3 по силуэту близки, а содержательно нужны три группы."
    )
    add_fig("11_pca_kmeans.png", "решение k-средних на плоскости главных компонент", 15.2)
    add_fig("12_pca_ward.png", "решение Уорда на той же плоскости, подвыборка 2 000 зёрен", 15.2)
    body(
        "На обеих проекциях картина одна. Кластер 1 — редкие точки внизу. "
        "Кластер 2 — левая, более рыхлая часть. Кластер 3 — правое плотное облако. "
        "Граница кластеров 2 и 3 проходит через соприкосновение облаков, поэтому "
        "часть точек там можно отнести и так, и так. Кластер 1 с ними почти не смешивается."
    )
    add_fig(
        "13_categorized_by_cluster.png",
        "категоризованная диаграмма рассеивания по кластерам k-средних",
        16.2,
    )
    body(
        "В панелях по одному кластеру видно то же без наложений. Кластер 1 занимает "
        "маленькую область внизу и не растянут по всей плоскости. Кластер 3 компактнее "
        "кластера 2. У кластера 2 больше пустого места внутри панели: он рыхлее."
    )

    centers = {int(row["cluster"]): row for row in s["centers_raw"]}
    gmean = s["global_mean"]
    body(
        "Номера кластеров упорядочены по убыванию медианной площади, поэтому кластер 1 — "
        "самые крупные зёрна. Ниже центры даны в исходных единицах: это средние восьми "
        "отобранных признаков внутри кластера."
    )
    caption_table("Центры кластеров k-средних в исходных единицах")
    center_headers = ["Признак", "Кластер 1", "Кластер 2", "Кластер 3", "Вся выборка"]
    center_rows = []
    for feature in s["kept"]:
        digits = 0 if feature == "Area" else 3
        center_rows.append(
            [
                RU[feature],
                num(centers[1][feature], digits),
                num(centers[2][feature], digits),
                num(centers[3][feature], digits),
                num(gmean[feature], digits),
            ]
        )
    add_table(center_headers, center_rows)
    add_fig(
        "14_centers_heatmap.png",
        "центры кластеров k-средних в стандартизованном масштабе",
        16.0,
    )
    add_fig(
        "15_box_by_cluster.png",
        "ящики с усами восьми признаков по кластерам k-средних, исходные единицы",
        16.2,
    )
    add_fig(
        "23_box_ward.png",
        "ящики с усами тех же признаков по кластерам метода Уорда, подвыборка 2 000 зёрен, исходные единицы",
        16.2,
    )
    add_fig(
        "24_class_by_cluster.png",
        "распределение сорта по кластерам k-средних и метода Уорда; метка в кластеризацию не входила",
        16.2,
    )

    c1, c2, c3 = centers[1], centers[2], centers[3]
    comp1 = next(row for row in s["composition_km"] if row["cluster"] == 1)
    comp2 = next(row for row in s["composition_km"] if row["cluster"] == 2)
    comp3 = next(row for row in s["composition_km"] if row["cluster"] == 3)
    sils = {row["cluster"]: row for row in s["sil_by_cluster"]}
    compact = {row["cluster"]: row for row in s["km_compact"]}

    def share_line(comp_row):
        items = sorted(comp_row["shares"].items(), key=lambda item: item[1], reverse=True)
        parts = [
            f"{CLASS_RU.get(name, name)} {num(100 * share, 1)} %"
            for name, share in items
            if share >= 0.01
        ]
        return ", ".join(parts)

    medians = {int(row["cluster"]): row for row in s["medians_raw"]}
    hier_comp = {row["cluster"]: row for row in s["composition_hier"]}
    body(
        "Ящики с усами на двух рисунках построены в исходных единицах по всем восьми признакам, "
        "которые вошли в расстояние. У k-средних кластер 1 отделён по площади: медиана "
        f"{num(medians[1]['Area'], 0)} пикселей против {num(medians[2]['Area'], 0)} "
        f"и {num(medians[3]['Area'], 0)} у кластеров 2 и 3. Ящики площади кластера 1 "
        "почти не пересекаются с остальными. Кластеры 2 и 3 расходятся по округлости и компактности: "
        f"медианы округлости {num(medians[2]['Roundness'], 3)} и {num(medians[3]['Roundness'], 3)}, "
        f"компактности {num(medians[2]['Compactness'], 3)} и {num(medians[3]['Compactness'], 3)}. "
        "Заполненность и солидность у трёх групп сидят на одной высоте и сильно перекрываются, "
        "поэтому по ним кластеры не читаются. У метода Уорда на 2 000 зёрнах форма ящиков та же: "
        "один кластер уходит вверх по площади, второй ниже по округлости, третий мельче и круглее. "
        "Методы расходятся не в портрете групп, а в точном положении границы между кластерами 2 и 3."
    )
    body(
        "Категориальный признак в массиве один — сорт. В расстояние он не входил, "
        "рисунок показывает, как уже полученные кластеры наполнены сортами. "
        f"У k-средних кластер 1 — {share_line(comp1)}. "
        f"Кластер 2 смешанный: {share_line(comp2)}. "
        f"Кластер 3: {share_line(comp3)}. "
        f"У Уорда на подвыборке кластер 1 — {share_line(hier_comp[1])}; "
        f"кластер 2 — {share_line(hier_comp[2])}; "
        f"кластер 3 — {share_line(hier_comp[3])}. "
        "Бомбей собирается в отдельный кластер у обоих методов. Хороз, Кали и Барбунья "
        "складываются в вытянутую группу, Дермасон и Шекер — в мелкую округлую. "
        "Сира — единственный сорт, который заметно делится между этими двумя группами, "
        "и именно здесь два метода ставят границу по-разному."
    )
    body(
        f"Кластер 1 содержит {compact[1]['n']} зёрен, это {num(100 * compact[1]['share'], 1)} % выборки. "
        f"Средняя площадь {num(c1['Area'], 0)} пикселей, тогда как по всей выборке среднее "
        f"{num(gmean['Area'], 0)}, а медиана {num(s['global_median']['Area'], 0)}. "
        f"Зёрна примерно в {num(c1['Area'] / gmean['Area'], 1)} раза крупнее среднего. "
        f"Округлость {num(c1['Roundness'], 3)} и компактность {num(c1['Compactness'], 3)} "
        f"близки к общим средним {num(gmean['Roundness'], 3)} и {num(gmean['Compactness'], 3)}. "
        "Группу выделяет размер, а не экстремальная форма. В стандартизованном масштабе "
        "площадь центра равна +4,09, а форм-фактор 1 равен −2,76: у очень крупного зерна "
        "отношение оси к площади маленькое. Среднее расстояние до центра "
        f"{num(compact[1]['mean_distance_to_center'], 2)}, силуэт кластера "
        f"{num(sils[1]['silhouette'], 3)}. Это самый чистый по силуэту кластер. "
        f"По метке сорта, которая в модель не входила, здесь {num(100 * comp1['dominant_share'], 1)} % "
        f"зёрен сорта {CLASS_RU[comp1['dominant_class']]}: {comp1['counts']['BOMBAY']} из "
        f"{compact[1]['n']}. Кластер 1 — крупные зёрна Бомбей."
    )
    body(
        f"Кластер 2 содержит {compact[2]['n']} зёрен ({num(100 * compact[2]['share'], 1)} %). "
        f"Средняя площадь {num(c2['Area'], 0)} — выше общего среднего, но далеко от кластера 1. "
        f"Округлость {num(c2['Roundness'], 3)} и компактность {num(c2['Compactness'], 3)} "
        "ниже, чем у двух других центров и ниже общих средних. Это средние и довольно крупные "
        "вытянутые зёрна. Силуэт кластера всего "
        f"{num(sils[2]['silhouette'], 3)}, среднее расстояние до центра "
        f"{num(compact[2]['mean_distance_to_center'], 2)}, максимальное "
        f"{num(compact[2]['max_distance_to_center'], 2)}. Группа рыхлая и граничит с кластером 3. "
        f"Состав метки смешанный: {share_line(comp2)}. "
        "Одного сорта здесь нет. Есть смесь Хороза, Кали и Барбуньи с заметной долей Сиры."
    )
    body(
        f"Кластер 3 — самый большой: {compact[3]['n']} зёрен ({num(100 * compact[3]['share'], 1)} %). "
        f"Средняя площадь {num(c3['Area'], 0)} ниже общего среднего. "
        f"Округлость {num(c3['Roundness'], 3)} и компактность {num(c3['Compactness'], 3)} "
        "максимальны среди трёх центров. Это мелкие округлые зёрна. "
        f"Силуэт {num(sils[3]['silhouette'], 3)}, среднее расстояние до центра "
        f"{num(compact[3]['mean_distance_to_center'], 2)} — кластер плотнее второго. "
        f"Состав метки: {share_line(comp3)}. "
        "Вместе Дермасон, Шекер и Сира дают основную массу группы."
    )
    caption_table("Компактность кластеров k-средних в стандартизованном пространстве")
    comp_rows = []
    for item in s["km_compact"]:
        comp_rows.append(
            [
                str(item["cluster"]),
                str(item["n"]),
                num(100 * item["share"], 1) + " %",
                num(item["mean_distance_to_center"], 2),
                num(item["median_distance_to_center"], 2),
                num(item["max_distance_to_center"], 2),
                num(sils[item["cluster"]]["silhouette"], 3),
            ]
        )
    add_table(
        ["Кластер", "n", "Доля", "Среднее до центра", "Медиана", "Максимум", "Силуэт"],
        comp_rows,
    )
    body(
        "Расстояния между центрами объясняют, какая пара слипается. Они посчитаны "
        "в том же стандартизованном пространстве."
    )
    caption_table("Расстояния между центрами k-средних")
    dist = s["km_centroid_distances"]
    labels = ["Кластер 1", "Кластер 2", "Кластер 3"]
    dist_rows = []
    for left in labels:
        dist_rows.append(
            [left]
            + ["—" if left == right else num(dist[left][right], 2) for right in labels]
        )
    add_table([""] + labels, dist_rows)
    body(
        f"Ближе всего центры 2 и 3: расстояние {num(dist['Кластер 2']['Кластер 3'], 2)}. "
        f"Кластер 1 дальше от обоих, особенно от кластера 3 "
        f"({num(dist['Кластер 1']['Кластер 3'], 2)}). "
        "Поэтому ошибки и расхождения методов ожидаются на границе вытянутых и мелких "
        "округлых зёрен, а не на крупных зёрнах Бомбей."
    )
    body(
        "Значимость признаков оценена критерием Краскела–Уоллиса: нормальность отвергнута, "
        "а объёмы кластеров сильно различаются, поэтому сравнение средних критерием Фишера "
        "было бы хуже обосновано. Нулевая гипотеза для каждого признака: распределение "
        "в трёх кластерах одно и то же. При n = 13 543 почти любой сдвиг даёт крошечное "
        "p-значение, поэтому рядом приведена сила эффекта ε² = H / (n − 1). "
        "Поправка Бонферрони для восьми признаков: порог 0,05 / 8 = 0,00625. "
        "Все восемь признаков его проходят. Различает их величина ε²."
    )
    caption_table("Критерий Краскела–Уоллиса по кластерам k-средних")
    sig_rows = []
    for row in s["significance"]:
        sig_rows.append(
            [
                RU[row["feature"]],
                num(row["H"], 1),
                pval(row["p_value"]),
                num(row["epsilon_squared"], 3),
            ]
        )
    add_table(["Признак", "H", "p", "ε²"], sig_rows)
    body(
        "Сильнее всего кластеры различаются форм-фактором 2 (ε² = 0,711), округлостью "
        "(0,689) и площадью (0,642). Компактность тоже сильный признак (0,504). "
        "Заполненность формально значима, но ε² = 0,057: практический вклад слабый. "
        "Её имело смысл оставить на этапе отбора, потому что она не была дублем, "
        "однако портрет кластера она почти не меняет. Содержательно группы разделены "
        "размером и округлостью, а не тем, насколько зерно заполняет описанный прямоугольник."
    )
    ext = s["external"]["kmeans_full"]
    km_ext_s = s["external"]["kmeans_on_hier_sample"]
    ward_ext = s["external"]["ward_sample"]
    between = s["external"]["between_methods_on_sample"]
    body(
        "Внешние метрики считают согласие с меткой сорта. Метка в обучение не входила. "
        "Скорректированный индекс Рэнда (ARI) равен 0, если совпадение не лучше случайного, "
        "и 1 при полном совпадении разбиений; номера групп не важны. Нормированная взаимная "
        "информация (NMI) тоже равна 1 при полном согласии. Однородность высокая, если в "
        "кластере один сорт. Полнота высокая, если сорт не размазан по нескольким кластерам. "
        "Уорд посчитан на 2 000 зёрнах, поэтому рядом стоит k-средних на той же подвыборке "
        "и на всей выборке."
    )
    caption_table("Внешние метрики относительно сорта: ARI, NMI, однородность и полнота")
    add_table(
        ["Метрика", "k-средних, вся выборка", "k-средних, 2 000", "Уорд, 2 000"],
        [
            ["ARI", num(ext["ari"], 3), num(km_ext_s["ari"], 3), num(ward_ext["ari"], 3)],
            ["NMI", num(ext["nmi"], 3), num(km_ext_s["nmi"], 3), num(ward_ext["nmi"], 3)],
            [
                "Однородность",
                num(ext["homogeneity"], 3),
                num(km_ext_s["homogeneity"], 3),
                num(ward_ext["homogeneity"], 3),
            ],
            [
                "Полнота",
                num(ext["completeness"], 3),
                num(km_ext_s["completeness"], 3),
                num(ward_ext["completeness"], 3),
            ],
        ],
    )
    caption_table("Согласие двух методов на общих 2 000 зёрнах")
    add_table(
        ["Метрика", "k-средних и Уорд"],
        [
            ["ARI", num(between["ari"], 3)],
            ["NMI", num(between["nmi"], 3)],
        ],
    )
    body(
        f"Полнота ({num(ext['completeness'], 3)} у k-средних на всей выборке) заметно выше "
        f"однородности ({num(ext['homogeneity'], 3)}): сорт обычно попадает в один кластер, "
        "но кластер содержит несколько сортов. Это прямое следствие k = 3 при семи сортах. "
        f"ARI около {num(ext['ari'], 2)} не означает, что кластеризация не удалась. "
        "Геометрия зерна группирует сорта крупнее, чем каталог. Бомбей восстанавливается "
        "почти точно. Хороз, Кали и Барбунья складываются в вытянутую группу. Дермасон, "
        "Шекер и большая часть Сиры складываются в мелкую округлую группу. "
        f"Между самими методами согласие сильнее: ARI = {num(between['ari'], 3)}, "
        f"NMI = {num(between['nmi'], 3)}."
    )
    caption_table("Состав кластеров k-средних по сортам, число зёрен")
    class_order = [row["class"] for row in s["classes"]]
    cross_rows = []
    for comp_row in s["composition_km"]:
        cross_rows.append(
            [str(comp_row["cluster"])]
            + [str(comp_row["counts"][name]) for name in class_order]
            + [str(comp_row["n"])]
        )
    add_table(
        ["Кластер"] + [CLASS_RU[name] for name in class_order] + ["Всего"],
        cross_rows,
        sizes=8,
    )

    heading("10. Сравнительный анализ решений и интерпретация")
    body(
        f"Согласованность двух решений на 2 000 общих зёрнах: "
        f"ARI = {num(between['ari'], 3)}, NMI = {num(between['nmi'], 3)}. "
        "Это сильное согласие алгоритмов из разных групп. Расхождения сидят на границе "
        "кластеров 2 и 3, а не в самом устройстве групп."
    )
    add_fig(
        "20_agreement.png",
        "сопряжённость кластеров двух методов на 2 000 зёрнах и состав кластеров k-средних по сортам",
        16.2,
    )
    body(
        "Тепловая карта средних z-значений, приведённая выше, — это профиль кластеров. "
        "Кластер 1 уходит в большую площадь и малый форм-фактор 2, кластер 3 — в высокую "
        "округлость и компактность, кластер 2 занимает промежуток по размеру и проигрывает "
        "по округлости."
    )
    medians = {int(row["cluster"]): row for row in s["medians_raw"]}
    caption_table("Медианы признаков по кластерам k-средних, исходные единицы")
    median_rows = []
    for feature in s["kept"]:
        digits = 0 if feature == "Area" else 3
        median_rows.append(
            [
                RU[feature],
                num(medians[1][feature], digits),
                num(medians[2][feature], digits),
                num(medians[3][feature], digits),
            ]
        )
    add_table(["Признак (медиана)", "Кластер 1", "Кластер 2", "Кластер 3"], median_rows, sizes=9)
    caption_table("Состав кластеров k-средних по сортам, %")
    class_order = [row["class"] for row in s["classes"]]
    percent_rows = []
    for comp_row in s["composition_km"]:
        percent_rows.append(
            [str(comp_row["cluster"])]
            + [num(100 * comp_row["shares"][name], 1) for name in class_order]
        )
    add_table(
        ["Кластер"] + [CLASS_RU[name] for name in class_order],
        percent_rows,
        sizes=8,
    )
    def pct(comp_row, name):
        return num(100 * comp_row["shares"][name], 1)

    body("Интерпретация кластеров k-средних:")
    body(
        f"Кластер 1 ({comp1['n']} зёрен) — крупные бобы. Медиана площади "
        f"{num(medians[1]['Area'], 0)} пикселей, это примерно в "
        f"{num(medians[1]['Area'] / medians[3]['Area'], 1)} раза больше, чем у кластера 3. "
        f"Округлость {num(medians[1]['Roundness'], 3)}, компактность {num(medians[1]['Compactness'], 3)}. "
        f"Состав: Бомбей {pct(comp1, 'BOMBAY')} %. Остальные сорта в этот кластер почти не попадают."
    )
    body(
        f"Кластер 2 ({comp2['n']} зёрен) — вытянутые зёрна среднего и крупного размера. "
        f"Медиана площади {num(medians[2]['Area'], 0)}, округлость {num(medians[2]['Roundness'], 3)} "
        f"(ниже, чем у двух других кластеров), компактность {num(medians[2]['Compactness'], 3)}. "
        f"Состав смешанный: Хороз {pct(comp2, 'HOROZ')} %, Кали {pct(comp2, 'CALI')} %, "
        f"Барбунья {pct(comp2, 'BARBUNYA')} %, Сира {pct(comp2, 'SIRA')} %."
    )
    body(
        f"Кластер 3 ({comp3['n']} зёрен) — мелкие округлые зёрна. Медиана площади "
        f"{num(medians[3]['Area'], 0)}, округлость {num(medians[3]['Roundness'], 3)}, "
        f"компактность {num(medians[3]['Compactness'], 3)}. "
        f"Состав: Дермасон {pct(comp3, 'DERMASON')} %, Шекер {pct(comp3, 'SEKER')} %, "
        f"Сира {pct(comp3, 'SIRA')} %. Бомбея в кластере нет."
    )
    body(
        "Форма структуры совпадает с предварительной оценкой по диаграммам рассеивания. "
        "Кластер 1 компактный и хорошо отделённый. Кластеры 2 и 3 — соприкасающиеся "
        "сгущения внутри основной массы: их делит в первую очередь округлость и размер, "
        "а не имя сорта. Сира единственная заметно делится между этими двумя кластерами."
    )
    hcenters = {int(row["cluster"]): row for row in s["hier_centers_raw"]}
    caption_table("Центры Уорда в исходных единицах, подвыборка 2 000 зёрен")
    hrows = []
    for feature in s["kept"]:
        digits = 0 if feature == "Area" else 3
        hrows.append(
            [
                RU[feature],
                num(hcenters[1][feature], digits),
                num(hcenters[2][feature], digits),
                num(hcenters[3][feature], digits),
            ]
        )
    add_table(["Признак", "Кластер 1", "Кластер 2", "Кластер 3"], hrows)
    body(
        f"У Уорда кластер 1 тоже крупный: средняя площадь {num(hcenters[1]['Area'], 0)} "
        f"против {num(c1['Area'], 0)} у k-средних. Кластер 2 менее округлый "
        f"({num(hcenters[2]['Roundness'], 3)} против {num(c2['Roundness'], 3)}), "
        f"кластер 3 более округлый и более мелкий "
        f"(площадь {num(hcenters[3]['Area'], 0)}, округлость {num(hcenters[3]['Roundness'], 3)}). "
        "Имена групп можно переносить с одного решения на другое."
    )
    body(
        f"С меткой сорта на той же подвыборке ARI равен {num(km_ext_s['ari'], 3)} у k-средних "
        f"и {num(ward_ext['ari'], 3)} у Уорда. Уорд чуть ближе к каталогу сортов, "
        "k-средних чуть лучше по внутренним индексам. Разница мала. Для описания зёрен "
        "оба решения говорят одно и то же, а как основное удобнее взять k-средних: "
        "оно построено на всей выборке и имеет чуть более высокую внутреннюю плотность."
    )
    h1 = next(row for row in s["composition_hier"] if row["cluster"] == 1)
    h2 = next(row for row in s["composition_hier"] if row["cluster"] == 2)
    h3 = next(row for row in s["composition_hier"] if row["cluster"] == 3)
    body(
        f"В подвыборке Уорда кластер 1 состоит из {h1['counts']['BOMBAY']} зёрен Бомбей "
        f"и не содержит других сортов. Кластер 2 снова смешанный: {share_line(h2)}. "
        f"Кластер 3: {share_line(h3)}. Расхождение с k-средних есть в доле Сиры: "
        "у k-средних заметная часть Сиры попадает в вытянутый кластер, у Уорда на этой "
        "подвыборке Сира почти целиком остаётся с мелкими округлыми. Это как раз граница, "
        "где облака соприкасаются. На силуэт она влияет сильнее, чем на общий вывод."
    )
    add_fig(
        "18_categorized_by_class.png",
        "категоризованная диаграмма по сорту; метка не использовалась при построении кластеров",
        16.2,
    )
    body(
        "Панели по сортам показывают, почему семь кластеров не возникают. Бомбей занимает "
        "отдельную область. Хороз, Кали и Барбунья лежат в одной половине плоскости. "
        "Дермасон, Шекер и Сира — в другой, причём Сира немного растянута к границе. "
        "Сорта внутри каждой тройки накрывают друг друга. Кластеризация честно собрала "
        "три морфологические группы, а не восстановила каталог из семи имён."
    )
    body(
        "Сравнение методов. Оба выделяют кластер крупных зёрен Бомбей и сходно делят "
        "основную массу на вытянутые и мелкие округлые зёрна; различается положение границы, "
        "в первую очередь у Сиры. По внутренним метрикам на общей подвыборке предпочтительнее "
        f"k-средних: силуэт {num(qs['silhouette'], 3)} против {num(qh['silhouette'], 3)}, "
        f"индекс Дэвиса–Болдина {num(qs['davies_bouldin'], 3)} против {num(qh['davies_bouldin'], 3)}, "
        f"индекс Калински–Харабаша {num(qs['calinski_harabasz'], 0)} против {num(qh['calinski_harabasz'], 0)}. "
        f"По внешним метрикам методы близки, Уорд чуть ближе к сортам: "
        f"ARI {num(ward_ext['ari'], 3)} против {num(km_ext_s['ari'], 3)}, "
        f"NMI {num(ward_ext['nmi'], 3)} против {num(km_ext_s['nmi'], 3)}. "
        "Иерархический метод полезен для выбора числа кластеров и чтения дендрограммы, "
        "k-средних — для итогового разбиения всей выборки и отнесения нового зерна к центру."
    )
    body(
        "Естественные группы в данных — это морфология зерна, а не семь имён каталога. "
        "Сорт однозначно восстанавливается только для Бомбея. Остальные сорта, особенно Сира, "
        f"распределены по двум большим кластерам, поэтому ARI относительно сорта около "
        f"{num(ext['ari'], 2)}, тогда как ARI между самими методами равен {num(between['ari'], 3)}, "
        f"а NMI между ними — {num(between['nmi'], 3)}."
    )

    heading("11. Влияние параметров алгоритма на качество решения")
    body(
        "Влияние параметров изучено для k-средних. Главный параметр — число кластеров k. "
        "Дополнительно проверено начальное приближение: при n_init = 10 алгоритм "
        "10 раз стартует из разных центров внутри одного запуска и оставляет лучшую "
        "по сумме квадратов попытку. Здесь сравнены десять таких запусков с разными "
        "начальными значениями генератора, от 0 до 9, против отчётного запуска с значением 42."
    )
    add_fig(
        "16_k_influence.png",
        "сумма квадратов, силуэт, индексы Дэвиса–Болдина и Калински–Харабаша при k от 2 до 10",
        16.2,
    )
    body(
        f"Сумма квадратов монотонно падает с ростом k: так происходит всегда, потому что "
        f"новый центр может только уменьшить или не изменить сумму. По одному этому графику "
        f"число групп не выбирают. Локоть не резкий; формальная точка излома около "
        f"k = {s['k_selection']['knee_k']} не совпадает с лучшим силуэтом."
    )
    body(
        f"Силуэт имеет явный максимум при k = 3 ({num(row3['silhouette'], 3)}). "
        f"Соседняя точка k = 2 близка ({num(row2['silhouette'], 3)}): отделение двух "
        "больших облаков уже даёт приличную структуру, а третий кластер добавляет "
        "изолированные крупные зёрна и немного улучшает среднее. При k = 4 силуэт "
        f"падает до {num(next(row for row in s['k_scan'] if row['k'] == 4)['silhouette'], 3)}, "
        "индекс Дэвиса–Болдина резко ухудшается до "
        f"{num(next(row for row in s['k_scan'] if row['k'] == 4)['davies_bouldin'], 3)}. "
        "Лишний центр режет плотную группу и портит разделение. Дальше, при k = 6 и 7, "
        "силуэт немного отыгрывает, но остаётся около 0,29, хуже чем при k = 3. "
        "Индекс Дэвиса–Болдина подтверждает тот же выбор: лучшее, то есть наименьшее, "
        f"значение {num(row3['davies_bouldin'], 3)} при k = 3. Индекс Калински–Харабаша "
        "предпочитает k = 2 и дальше в основном снижается; как единственный критерий "
        "он здесь слишком сильно награждает крупное разделение и не видит маленький, "
        "но далёкий кластер. Поэтому он использован как дополнение, а не как решающий голос."
    )
    body(
        "Практический вывод по k: параметр сильно влияет на решение. Переход от 3 к 4 "
        "уже заметно ухудшает силуэт и индекс Дэвиса–Болдина. Переход к семи, по числу "
        "сортов, не создаёт семь плотных групп. Отчётное k = 3 — это компромисс, "
        "на котором сходятся рисунок, силуэт и индекс Дэвиса–Болдина."
    )
    body(
        "То же число кластеров проверено для метода Уорда. Дерево, построенное на 2 000 зёрнах, "
        "обрезано при k от 2 до 10. Компактность — среднее расстояние точки до своего центра, "
        "отделимость — минимальное расстояние между центрами. Индекс Данна равен отношению "
        "минимального зазора между точками разных кластеров к максимальному диаметру кластера: "
        "больше — лучше. ARI снова внешний, с меткой сорта на этой подвыборке."
    )
    add_fig(
        "25_ward_k.png",
        "влияние числа кластеров на качество разбиения метода Уорда: силуэт, компактность, "
        "отделимость, индекс Данна и ARI",
        16.2,
    )
    caption_table("Метрики метода Уорда при числе кластеров от 2 до 10")
    ward_rows = []
    for row in s["ward_k_scan"]:
        mark = " ←" if row["k"] == k else ""
        ward_rows.append(
            [
                str(row["k"]) + mark,
                num(row["silhouette"], 3),
                num(row["mean_distance_to_center"], 2),
                num(row["min_centroid_distance"], 2),
                num(row["dunn"], 3),
                num(row["ari"], 3),
            ]
        )
    add_table(
        ["k", "Силуэт", "Ср. до центра", "Мин. между центрами", "Индекс Данна", "ARI"],
        ward_rows,
    )
    ward_by_k = {row["k"]: row for row in s["ward_k_scan"]}
    ward_first = s["ward_k_scan"][0]
    ward_last = s["ward_k_scan"][-1]
    ward_sil = max(s["ward_k_scan"], key=lambda row: row["silhouette"])
    ward_ari = max(s["ward_k_scan"], key=lambda row: row["ari"])
    ward_at = ward_by_k[k]
    distances = [row["mean_distance_to_center"] for row in s["ward_k_scan"]]
    compact_phrase = (
        "монотонно уменьшается"
        if all(left >= right - 1e-9 for left, right in zip(distances, distances[1:]))
        else "в целом уменьшается"
    )
    body(
        f"С ростом k среднее расстояние до центра {compact_phrase}: "
        f"с {num(ward_first['mean_distance_to_center'], 2)} при k = {ward_first['k']} "
        f"до {num(ward_last['mean_distance_to_center'], 2)} при k = {ward_last['k']}. "
        f"Минимальное расстояние между центрами при этом меняется от "
        f"{num(ward_first['min_centroid_distance'], 2)} до {num(ward_last['min_centroid_distance'], 2)}: "
        "лишний разрез сближает соседние группы. "
        + (
            f"Силуэт максимален как раз при принятом k = {k} ({num(ward_at['silhouette'], 3)}). "
            if ward_sil["k"] == k
            else (
                f"Силуэт максимален при k = {ward_sil['k']} ({num(ward_sil['silhouette'], 3)}); "
                f"при принятом k = {k} он равен {num(ward_at['silhouette'], 3)}. "
            )
        )
        + f"Индекс Данна при k = {k} равен {num(ward_at['dunn'], 3)}, "
        f"ARI с сортом — {num(ward_at['ari'], 3)}. "
        f"Наибольший ARI на этом срезе — {num(ward_ari['ari'], 3)} при k = {ward_ari['k']}. "
        "Рост ARI при большем k значит, что дробление чуть ближе к семи именам каталога, "
        "но дендрограмма и внутренние индексы этого дробления не требуют. "
        "Компромисс тот же, что у k-средних: k = 3 оставляет отдельный кластер крупных зёрен "
        "и не режет две большие группы на части без скачка расстояния слияния."
    )
    add_fig(
        "17_stability.png",
        "согласие десяти запусков k-средних при k = 3 с отчётным решением",
        15.0,
    )
    unstable = [row for row in s["stability"] if row["ari_with_seed_42"] < 0.99]
    body(
        f"Среднее ARI десяти запусков с отчётным решением равно {num(s['stability_ari_mean'], 3)}, "
        f"минимум — {num(s['stability_ari_min'], 3)}. В большинстве запусков разбиение "
        f"совпадает с отчётным (ARI не ниже 0,996). В {len(unstable)} запусках из 10 "
        "алгоритм останавливается в соседнем локальном минимуме: ARI около 0,75, "
        "а сумма квадратов выше, чем у отчётного решения "
        f"({num(s['k_scan'][1]['inertia'], 0)}). Начальное приближение, даже при десяти "
        "внутренних попытках, иногда не находит лучший из найденных минимумов. "
        "Для отчёта оставлено решение с начальным значением 42: среди сравнённых запусков "
        "у него меньшая сумма квадратов. Качество здесь зависит от старта слабее, чем от k, "
        "но зависимость есть, и её снимают повторные запуски, а не один старт."
    )
    body(
        "Отдельно ещё раз виден масштаб, хотя это не параметр k-средних, а условие задачи. "
        f"Без стандартизации согласие с отчётным разбиением падает до ARI = "
        f"{num(scale['ari_with_standardized'], 3)}, а силуэт такого разбиения в общей "
        f"z-шкале равен {num(scale['silhouette_raw_solution_in_z'], 3)} против "
        f"{num(scale['silhouette_standardized'], 3)}. Менять k, не выровняв шкалы, "
        "бессмысленно: расстояние будет другим."
    )
    heading("12. Выводы")
    bombay_out = next(row for row in s["outliers"]["by_class"] if row["class"] == "BOMBAY")
    bullet(
        f"После удаления {s['n_duplicates_removed']} повторов в работе n = {s['n']:,}".replace(",", " ")
        + ", пропущенных значений нет. Гипотеза о нормальности отвергнута для всех "
        f"{s['n_features_raw']} признаков и критерием Шапиро–Уилка, и критерием "
        "Д’Агостино–Пирсона. Объекты за пределами полуторного межквартильного размаха "
        f"сохранены: у сорта Бомбей выбросными оказываются {num(100 * bombay_out['share_outlier'], 1)} % зёрен. "
        "Это крупные бобы отдельной группы."
    )
    bullet(
        f"Признаки размера и формы сильно связаны. По порогу |r| ≥ {num(s['corr_threshold'], 2)} "
        f"оставлено {len(s['kept'])} признаков: площадь и показатели формы. "
        "У форм-факторов 1 и 2 и у компактности VIF выше 10, площадь при этом не дублируется "
        f"(VIF = {num(next(row['vif'] for row in s['selected_profile'] if row['feature'] == 'Area'), 2)}). "
        f"Без стандартизации согласие с отчётным разбиением падает до ARI = "
        f"{num(scale['ari_with_standardized'], 3)}."
    )
    bullet(
        f"Число кластеров k = {k}. Средний силуэт максимален при k = 3 "
        f"({num(row3['silhouette'], 3)}), индекс Дэвиса–Болдина там же наименьший "
        f"({num(row3['davies_bouldin'], 3)}). Диаграмма локтя плавная, формальная точка "
        f"наибольшей кривизны — k = {s['k_selection']['knee_k']}. При k = 7, по числу сортов, "
        f"силуэт равен {num(row7['silhouette'], 3)}. У метода Уорда силуэт тоже максимален "
        f"при k = 3 ({num(ward_at['silhouette'], 3)})."
    )
    bullet(
        f"Получены три морфологические группы. Кластер 1 — {compact[1]['n']} крупных зёрен "
        f"({num(100 * comp1['dominant_share'], 1)} % сорта Бомбей). "
        "Кластер 2 — вытянутые зёрна среднего и крупного размера: Хороз, Кали, Барбунья "
        "и часть Сиры. Кластер 3 — мелкие округлые зёрна: Дермасон, Шекер и остальная Сира. "
        "Группы разделены площадью, округлостью и компактностью. Заполненность почти не различает кластеры."
    )
    bullet(
        f"Методы из двух групп согласованы: на 2 000 общих зёрнах ARI = {num(between['ari'], 3)}, "
        f"NMI = {num(between['nmi'], 3)}. На этой подвыборке k-средних плотнее по внутренним индексам "
        f"(силуэт {num(qs['silhouette'], 3)} против {num(qh['silhouette'], 3)}), "
        f"Уорд чуть ближе к метке сорта (ARI {num(ward_ext['ari'], 3)} против {num(km_ext_s['ari'], 3)}). "
        "Портрет групп у обоих методов один."
    )
    bullet(
        f"С меткой сорта, которая в алгоритмы не входила, ARI k-средних равен {num(ext['ari'], 3)}, "
        f"полнота {num(ext['completeness'], 3)} выше однородности {num(ext['homogeneity'], 3)}. "
        "Бомбей собирается в отдельный кластер. Остальные сорта лежат в двух больших группах, "
        "Сира делится между ними. Наибольший ARI на сетке k-средних — "
        f"{num(max(row['ari'] for row in s['k_scan']), 3)} при k = "
        f"{max(s['k_scan'], key=lambda row: row['ari'])['k']}: более дробное разбиение ближе к каталогу, "
        "но по силуэту и индексу Дэвиса–Болдина оно хуже."
    )
    bullet(
        f"На качество сильнее всего влияет число кластеров. При десяти стартах k-средних среднее "
        f"ARI с отчётным решением равно {num(s['stability_ari_mean'], 3)}, минимум — "
        f"{num(s['stability_ari_min'], 3)}. Для отчёта оставлен запуск с начальным значением 42: "
        "среди сравнённых у него меньшая сумма квадратов. У метода Уорда рост k делает группы "
        f"плотнее (среднее расстояние до центра {num(ward_first['mean_distance_to_center'], 2)} → "
        f"{num(ward_last['mean_distance_to_center'], 2)}) и сближает соседние центры, "
        f"а ARI с сортом растёт до {num(ward_ari['ari'], 3)} при k = {ward_ari['k']}."
    )

    heading("13. Заключение")
    body(
        "Цель работы выполнена. Массив Dry Bean подготовлен к кластеризации: повторы удалены, "
        "нормальность и выбросы проверены, избыточные признаки убраны по корреляции, оставшиеся "
        "восемь стандартизованы. По диаграммам рассеивания, силуэту и индексу Дэвиса–Болдина "
        "принято три кластера. Решение построено методом k-средних на всей выборке и иерархическим "
        "методом Уорда на подвыборке 2 000 зёрен. Метка сорта использована только как внешняя проверка."
    )
    body(
        f"В данных находятся три морфологические группы, а не семь имён каталога. "
        f"Крупные зёрна Бомбей образуют отдельный кластер из {compact[1]['n']} объектов. "
        "Основная масса делится на вытянутые и мелкие округлые зёрна; граница проходит по "
        "округлости и размеру и задевает сорт Сира. Оба метода описывают одни и те же группы "
        f"(ARI = {num(between['ari'], 3)}). Для итогового разбиения всей выборки удобнее k-средних: "
        "оно построено на всех зёрнах и на общей подвыборке чуть плотнее. Метод Уорда нужен "
        "для дендрограммы и независимой проверки того же k = 3. Семь сортов целиком по геометрии "
        "зерна не разделяются: соседние сорта накрывают друг друга."
    )

    heading("14. Список использованных источников")
    reference(
        "1. Koklu M., Ozkan I. A. Multiclass classification of dry beans using computer vision "
        "and machine learning techniques // Computers and Electronics in Agriculture. 2020. "
        "Vol. 174. 105507. DOI: 10.1016/j.compag.2020.105507."
    )
    reference(
        "2. Dry Bean Dataset [Электронный ресурс] // UCI Machine Learning Repository. "
        "URL: https://archive.ics.uci.edu/dataset/602/dry+bean+dataset (дата обращения: 11.12.2026)."
    )
    reference(
        "3. Shapiro S. S., Wilk M. B. An analysis of variance test for normality (complete samples) "
        "// Biometrika. 1965. Vol. 52, № 3/4. P. 591–611."
    )
    reference(
        "4. D’Agostino R. B., Pearson E. S. Tests for departure from normality. Empirical results "
        "for the distributions of b2 and √b1 // Biometrika. 1973. Vol. 60, № 3. P. 613–622."
    )
    reference(
        "5. Kruskal W. H., Wallis W. A. Use of ranks in one-criterion variance analysis "
        "// Journal of the American Statistical Association. 1952. Vol. 47, № 260. P. 583–621."
    )
    reference(
        "6. Rousseeuw P. J. Silhouettes: a graphical aid to the interpretation and validation "
        "of cluster analysis // Journal of Computational and Applied Mathematics. 1987. Vol. 20. P. 53–65."
    )
    reference(
        "7. Davies D. L., Bouldin D. W. A cluster separation measure // IEEE Transactions on "
        "Pattern Analysis and Machine Intelligence. 1979. Vol. PAMI-1, № 2. P. 224–227."
    )
    reference(
        "8. Caliński T., Harabasz J. A dendrite method for cluster analysis "
        "// Communications in Statistics. 1974. Vol. 3, № 1. P. 1–27."
    )
    reference(
        "9. Ward J. H. Hierarchical grouping to optimize an objective function "
        "// Journal of the American Statistical Association. 1963. Vol. 58, № 301. P. 236–244."
    )
    reference(
        "10. Hubert L., Arabie P. Comparing partitions // Journal of Classification. 1985. "
        "Vol. 2, № 1. P. 193–218."
    )
    reference(
        "11. Dunn J. C. Well-separated clusters and optimal fuzzy partitions "
        "// Journal of Cybernetics. 1974. Vol. 4, № 1. P. 95–104."
    )
    reference(
        "12. Scikit-learn: clustering [Электронный ресурс]. "
        "URL: https://scikit-learn.org/stable/modules/clustering.html (дата обращения: 11.12.2026)."
    )

    saved = None
    for candidate in (
        OUT,
        OUT.with_name("Отчет_кластеризация_обновленный.docx"),
        OUT.with_name("Отчет_кластеризация_итог.docx"),
    ):
        try:
            doc.save(candidate)
            saved = candidate
            break
        except PermissionError:
            continue
    if saved is None:
        raise PermissionError("Все файлы отчёта открыты в Word, сохранить некуда")
    print(f"Saved {saved}")
    print(f"Figures: {fig_no}, tables: {tab_no}")


if __name__ == "__main__":
    main()
