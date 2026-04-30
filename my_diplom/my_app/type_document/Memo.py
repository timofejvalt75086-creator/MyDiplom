from my_app.models import document
from django.http import HttpResponse
from django.shortcuts import get_object_or_404
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from django.utils import timezone


def _add_paragraph(word_doc, text, bold=False, size=14, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=0, first_line_indent=None):
    p = word_doc.add_paragraph()
    p.alignment = alignment
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    if first_line_indent is not None:
        p.paragraph_format.first_line_indent = Cm(first_line_indent)
    run = p.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(size)
    run.bold = bold
    return p


def _add_empty_line(word_doc, count=1):
    for _ in range(count):
        p = word_doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run()
        run.font.size = Pt(6)


def _remove_cell_borders(table):
    for row in table.rows:
        for cell in row.cells:
            tc = cell._element
            tcPr = tc.get_or_add_tcPr()
            tcBorders = tcPr.find(qn('w:tcBorders'))
            if tcBorders is not None:
                tcPr.remove(tcBorders)
            tcBorders = tcPr.makeelement(qn('w:tcBorders'), {})
            for border_name in ('top', 'left', 'bottom', 'right'):
                border_el = tcBorders.makeelement(qn(f'w:{border_name}'), {
                    qn('w:val'): 'none', qn('w:sz'): '0',
                    qn('w:space'): '0', qn('w:color'): 'auto'
                })
                tcBorders.append(border_el)
            tcPr.append(tcBorders)


def _fill_sig_cell(cell, text, alignment=WD_ALIGN_PARAGRAPH.LEFT, size=14):
    p = cell.paragraphs[0]
    p.alignment = alignment
    run = p.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(size)


def _month_genitive(month_number):
    months = {
        1: 'января', 2: 'февраля', 3: 'марта', 4: 'апреля',
        5: 'мая', 6: 'июня', 7: 'июля', 8: 'августа',
        9: 'сентября', 10: 'октября', 11: 'ноября', 12: 'декабря'
    }
    return months.get(month_number, '')


def download_memo_word(request, doc_id):
    doc_obj = get_object_or_404(document, id=doc_id, document_type='memo')

    word_doc = Document()

    # === ПОЛЯ (ГОСТ Р 7.0.97-2016) ===
    section = word_doc.sections[0]
    section.left_margin = Cm(3)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)

    # === СТИЛЬ ===
    style = word_doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(14)
    style.paragraph_format.line_spacing = 1.15
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)

    local_time = timezone.localtime(doc_obj.created_at)
    inspector_name = doc_obj.get_inspector_display()

    # ================================================================
    # АДРЕСАТ (правый верхний угол)
    # ================================================================
    _add_paragraph(
        word_doc,
        'Руководителю Инспекции\nгосударственного жилищного надзора\nВолгоградской области \nКроман Валерии Александровне',
        size=14, alignment=WD_ALIGN_PARAGRAPH.RIGHT, space_after=2
    )
    

    _add_empty_line(word_doc)

    # ================================================================
    # ОТ КОГО
    # ================================================================
    _add_paragraph(
        word_doc,
        f'от инспектора {inspector_name}',
        size=14, alignment=WD_ALIGN_PARAGRAPH.RIGHT, space_after=6
    )

    _add_empty_line(word_doc, 2)

    # ================================================================
    # ЗАГОЛОВОК
    # ================================================================
    _add_paragraph(word_doc, 'СЛУЖЕБНАЯ ЗАПИСКА', bold=True, size=16, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)

    _add_empty_line(word_doc)

    # ================================================================
    # ДАТА И НОМЕР
    # ================================================================
    t = word_doc.add_table(rows=1, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.columns[0].width = Cm(8)
    t.columns[1].width = Cm(7.5)
    _remove_cell_borders(t)

    p_left = t.cell(0, 0).paragraphs[0]
    p_left.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p_left.add_run(
        f'{local_time.strftime("%d")} {_month_genitive(local_time.month)} {local_time.year} г.'
    )
    r.font.name = 'Times New Roman'
    r.font.size = Pt(14)

    p_right = t.cell(0, 1).paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r2 = p_right.add_run(f'№ {doc_obj.number}')
    r2.font.name = 'Times New Roman'
    r2.font.size = Pt(14)

    _add_empty_line(word_doc)

    # ================================================================
    # ТЕМА
    # ================================================================
    if doc_obj.violation:
        subject = (
            f'О результатах мониторинга жилищного фонда по адресу: {doc_obj.address} '
            f'и выявленных нарушениях'
        )
    else:
        subject = (
            f'О результатах мониторинга жилищного фонда по адресу: {doc_obj.address}'
        )

    _add_paragraph(
        word_doc,
        f'{subject}',
        bold=True, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=6
    )

    _add_empty_line(word_doc)

    # ================================================================
    # ОСНОВНАЯ ЧАСТЬ
    # ================================================================
    _add_paragraph(
        word_doc,
        'Довожу до Вашего сведения следующее.',
        size=14, first_line_indent=1.25, space_after=6
    )

    if doc_obj.violation:
        violation = doc_obj.violation
        violation_time = timezone.localtime(violation.created_at)
        uk_name = violation.management_company or 'управляющая организация (не указана)'

        _add_paragraph(
            word_doc,
            f'В ходе мониторинга состояния жилищного фонда, проведённого '
            f'{violation_time.strftime("%d")} {_month_genitive(violation_time.month)} '
            f'{violation_time.year} г. по адресу: {doc_obj.address}, '
            f'находящемуся в управлении {uk_name}, '
            f'выявлены следующие нарушения обязательных требований:',
            size=14, first_line_indent=1.25, space_after=4
        )

        _add_paragraph(
            word_doc,
            f'— {violation.type_of_violation}.',
            size=14, first_line_indent=1.25, space_after=6
        )

        _add_paragraph(
            word_doc,
            f'Указанные нарушения свидетельствуют о ненадлежащем исполнении '
            f'{uk_name} обязанностей по содержанию и текущему ремонту общего имущества '
            f'многоквартирного дома в соответствии с ч. 2.3 ст. 161 Жилищного кодекса '
            f'Российской Федерации, Правилами содержания общего имущества '
            f'в многоквартирном доме, утверждёнными постановлением Правительства '
            f'Российской Федерации от 13.08.2006 № 491.',
            size=14, first_line_indent=1.25, space_after=6
        )
    else:
        _add_paragraph(
            word_doc,
            f'В ходе мониторинга состояния жилищного фонда по адресу: {doc_obj.address} '
            f'выявлены нарушения обязательных требований к содержанию и текущему ремонту '
            f'общего имущества многоквартирного дома.',
            size=14, first_line_indent=1.25, space_after=6
        )

    # ================================================================
    # ПРОСИТЕЛЬНАЯ ЧАСТЬ
    # ================================================================
    _add_paragraph(
        word_doc,
        'На основании изложенного прошу:',
        size=14, first_line_indent=1.25, space_after=4
    )

    _add_paragraph(
        word_doc,
        '1. Рассмотреть представленную информацию в рамках осуществления '
        'регионального государственного жилищного надзора.',
        size=14, first_line_indent=1.25, space_after=2
    )

    _add_paragraph(
        word_doc,
        '2. Принять решение о проведении внеплановой проверки в отношении '
        'управляющей организации при наличии оснований, предусмотренных '
        'Федеральным законом от 31.07.2020 № 248-ФЗ «О государственном контроле '
        '(надзоре) и муниципальном контроле в Российской Федерации».',
        size=14, first_line_indent=1.25, space_after=2
    )

    _add_paragraph(
        word_doc,
        '3. Обеспечить направление предписания об устранении выявленных нарушений '
        'в адрес управляющей организации.',
        size=14, first_line_indent=1.25, space_after=6
    )

    # ================================================================
    # ПРИЛОЖЕНИЯ
    # ================================================================
    _add_paragraph(word_doc, 'Приложения:', bold=True, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=2)

    _add_paragraph(word_doc, '1. Материалы фотофиксации — на ___ л.', size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=2)

    _add_paragraph(word_doc, '2. Копии обращений граждан (при наличии) — на ___ л.', size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=6)

    _add_empty_line(word_doc, 3)

    # ================================================================
    # ПОДПИСЬ
    # ================================================================
    sig = word_doc.add_table(rows=2, cols=3)
    sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    sig.columns[0].width = Cm(5)
    sig.columns[1].width = Cm(5)
    sig.columns[2].width = Cm(5.5)
    _remove_cell_borders(sig)

    _fill_sig_cell(sig.cell(0, 0), 'Инспектор')
    _fill_sig_cell(sig.cell(0, 1), '________________', WD_ALIGN_PARAGRAPH.CENTER)
    _fill_sig_cell(sig.cell(0, 2), f'/ {inspector_name} /', WD_ALIGN_PARAGRAPH.CENTER)
    _fill_sig_cell(sig.cell(1, 0), '', size=9)
    _fill_sig_cell(sig.cell(1, 1), '(подпись)', WD_ALIGN_PARAGRAPH.CENTER, size=9)
    _fill_sig_cell(sig.cell(1, 2), '(расшифровка)', WD_ALIGN_PARAGRAPH.CENTER, size=9)

    _add_empty_line(word_doc)

    _add_paragraph(
        word_doc,
        f'«{local_time.strftime("%d")}» {_month_genitive(local_time.month)} {local_time.year} г.',
        size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=0
    )

    # === ОТПРАВКА ===
    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )
    response['Content-Disposition'] = f'attachment; filename="sluzhebnaya_zapiska_{doc_obj.number}.docx"'
    word_doc.save(response)
    return response
