"""Сборка доклада ученому совету."""

from __future__ import annotations

import re
from pathlib import Path

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm

from data import ENGAGEMENT, UNIVERSITY, UNIVERSITY_FULL
from docx_kit import (
    PLACEHOLDER,
    add_body,
    add_bullet,
    add_caption,
    add_heading_text,
    cell_text,
    new_doc,
    prevent_row_split,
    rich_runs,
    set_run_font,
    set_table_widths,
)
from speech import SPEECH, federal_rows, internal_rows

OUT = Path(__file__).resolve().parents[2] / "materials" / "Ученый_совет_МП_2025-2026_доклад.docx"


def _hrule(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "12")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "C4A46A")
    pBdr.append(bottom)
    pPr.append(pBdr)


def title_page(doc):
    for _ in range(2):
        spacer = doc.add_paragraph()
        spacer.paragraph_format.space_after = Pt(0)
        run = spacer.add_run("")
        set_run_font(run, 14)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run("МИНОБРНАУКИ РОССИИ")
    set_run_font(run, 12, "0B2545", bold=True)
    _hrule(p)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(UNIVERSITY_FULL[0].upper() + UNIVERSITY_FULL[1:])
    set_run_font(run, 13, "0B2545", bold=True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(18)
    run = p.add_run("Ученому совету")
    set_run_font(run, 14, "8C2F39", italic=True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(8)
    run = p.add_run("ДОКЛАД")
    set_run_font(run, 22, "0B2545", bold=True)

    add_body(
        doc,
        "О результатах реализации молодежной политики и воспитательной деятельности в 2025/26 учебном году и перспективах на 2026/27 учебный год",
        indent=False,
        center=True,
        justify=False,
        size=16,
        bold=True,
        space_after=16,
    )

    add_body(
        doc,
        "{{Должность и ФИО докладчика}}",
        indent=False,
        center=True,
        justify=False,
        size=14,
        space_before=12,
        space_after=2,
    )
    add_body(
        doc,
        "{{Дата заседания ученого совета}}",
        indent=False,
        center=True,
        justify=False,
        size=14,
        space_after=18,
    )

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(28)
    run = p.add_run("Орел")
    set_run_font(run, 14, "0B2545")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("2026")
    set_run_font(run, 14, "0B2545")

    doc.add_page_break()


def how_to(doc):
    add_heading_text(doc, "Как пользоваться текстом", 1)
    add_body(
        doc,
        "Курсивом в квадратных скобках набраны пометки для заполнения. В них сказано, какую цифру или факт поставить и что уже лежит в рабочих материалах. Перед заседанием пометку заменяют утвержденным данным и из текста убирают. Пометки в зале не зачитывают.",
    )
    add_body(
        doc,
        "Там, где в рабочих материалах цифра уже есть, она приведена внутри пометки и помечена как черновик. Это не согласованный итог. Оглашать ее можно после сверки с подразделением, которое ведет направление, и после решения, что период цифры совпадает с 2025/26 учебным годом.",
    )
    add_body(
        doc,
        "Последовательность разделов следует докладу заместителя Министра науки и высшего образования Российской Федерации О.В. Петровой о ценностных ориентирах государственной политики в высшей школе: ценности и национальные цели, задачи до 2030 года, система работы, семья и социальная устойчивость, патриотическое воспитание, туризм и оздоровление, добровольчество и спорт, самоуправление. Слайд конкурса команд вузов в этой логике заменен блоком показателей, достижений и проектов, в которых участвовал университет. Дальше идут профессиональный трек, зоны, которые требуют решения, и задачи на 2026/27 год.",
    )
    add_body(
        doc,
        "Заключительная формула взята из Послания Президента Федеральному Собранию 29 февраля 2024 года. В макете презентации, который использовался как образец композиции, она отнесена к Указу № 309. В тексте указа этой фразы нет, поэтому в докладе стоит источник, которому фраза принадлежит.",
    )
    add_body(
        doc,
        "Номера слайдов в скобках совпадают с презентацией, которая идет вместе с докладом.",
    )


def body(doc):
    for kind, text in SPEECH:
        if kind == "h":
            add_heading_text(doc, text, 1)
        else:
            add_body(doc, text)


def add_table(doc, headers, rows, widths):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    set_table_widths(table, widths)
    for cell, header in zip(table.rows[0].cells, headers):
        cell_text(cell, header, size=10, bold=True, color="FFFFFF", fill="0B2545", center=True)
    prevent_row_split(table.rows[0])
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for r_index, row in enumerate(rows):
        fill = "F7F4EE" if r_index % 2 == 0 else "FFFFFF"
        for cell, value, width_role in zip(table.rows[r_index + 1].cells, row, headers):
            center = width_role in {"№", "Единица", "Значение"}
            cell_text(cell, value, size=10, fill=fill, center=center)
        prevent_row_split(table.rows[r_index + 1])
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(6)
    return table


def appendices(doc):
    doc.add_page_break()
    add_heading_text(doc, "Приложение 1. Свод вовлеченности обучающихся очной формы", 1)
    add_body(
        doc,
        "Знаменатель долевых показателей — контингент очной формы. {{Вставить контингент и дату.}} Значение в таблицу вносит управление после свода институтов и факультетов. Пометка в последнем столбце говорит, как не смешать числители.",
        indent=False,
        justify=True,
    )
    rows = []
    for number, short, full, unit, rule in ENGAGEMENT:
        rows.append((number, full, unit, "{{вставить}}", "{{" + rule + "}}"))
    add_caption(doc, "Таблица 1. Показатели вовлеченности за 2025/26 учебный год")
    add_table(
        doc,
        ["№", "Показатель", "Единица", "Значение", "Как считать"],
        rows,
        [1.1, 6.4, 2.2, 2.2, 4.6],
    )

    add_heading_text(doc, "Приложение 2. Проекты и контуры участия", 1)
    add_body(
        doc,
        "Строка остается в материалах совета, только если участие в 2025/26 учебном году подтверждено. Иначе ее снимают и со слайда, и из устного доклада.",
        indent=False,
    )
    add_caption(doc, "Таблица 2. Федеральные и партнерские контуры")
    add_table(
        doc,
        ["Контур", "Что вставить"],
        federal_rows(),
        [5.5, 11.0],
    )
    add_caption(doc, "Таблица 3. Проекты университета и региональные форматы")
    add_table(
        doc,
        ["Проект", "Что вставить"],
        internal_rows(),
        [5.5, 11.0],
    )

    add_heading_text(doc, "Приложение 3. Перечень пометок в тексте доклада", 1)
    add_body(
        doc,
        "Список собран из текста автоматически. Им удобно пользоваться как чек-листом перед рассылкой: пометка закрыта, когда в докладе вместо нее стоит утвержденная формулировка.",
        indent=False,
    )
    seen = []
    for kind, text in SPEECH:
        for item in PLACEHOLDER.findall(text):
            cleaned = re.sub(r"\s+", " ", item).strip()
            if cleaned not in seen:
                seen.append(cleaned)
    for index, item in enumerate(seen, 1):
        add_bullet(doc, f"{index}. {item}")


def build() -> Path:
    doc = new_doc()
    title_page(doc)
    how_to(doc)
    body(doc)
    appendices(doc)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    return OUT


if __name__ == "__main__":
    print(build())
