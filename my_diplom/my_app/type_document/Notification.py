from my_app.models import document
from django.http import HttpResponse
from django.shortcuts import get_object_or_404
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from datetime import timedelta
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


def download_notification_word(request, doc_id):
    doc_obj = get_object_or_404(document, id=doc_id, document_type='notification')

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

    # Даты проверки
    start_date = local_time
    end_date = start_date + timedelta(days=5)

    # ================================================================
    # ШАПКА
    # ================================================================
    _add_paragraph(
        word_doc,
        'ИНСПЕКЦИЯ ГОСУДАРСТВЕННОГО ЖИЛИЩНОГО НАДЗОРА\nВОЛГОГРАДСКОЙ ОБЛАСТИ',
        bold=True, size=13,
        alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=2
    )

    _add_paragraph(
        word_doc,
        '____________________________________________________________',
        size=10, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=2
    )

    _add_paragraph(
        word_doc,
        '400074, г. Волгоград, ул. Козловская, д. 39а\n'
        'тел.: (8442) 35-21-50, факс: (8442) 35-21-46\n'
        'e-mail: volga_gzhi@volganet.ru',
        size=10, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=6
    )

    # ================================================================
    # ДАТА / НОМЕР / ГОРОД
    # ================================================================
    t = word_doc.add_table(rows=1, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.columns[0].width = Cm(8)
    t.columns[1].width = Cm(7.5)
    _remove_cell_borders(t)

    p_left = t.cell(0, 0).paragraphs[0]
    p_left.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p_left.add_run(f'от {local_time.strftime("%d.%m.%Y")} г.   № {doc_obj.number}')
    r.font.name = 'Times New Roman'
    r.font.size = Pt(14)

    p_right = t.cell(0, 1).paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r2 = p_right.add_run('г. Волгоград')
    r2.font.name = 'Times New Roman'
    r2.font.size = Pt(14)

    _add_empty_line(word_doc)

    

    # ================================================================
    # ЗАГОЛОВОК
    # ================================================================
    _add_paragraph(word_doc, 'УВЕДОМЛЕНИЕ', bold=True, size=16, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)

    _add_paragraph(
        word_doc,
        'о проведении проверки соблюдения обязательных требований',
        size=12, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=6
    )

    _add_empty_line(word_doc)

    # ================================================================
    # ОСНОВНАЯ ЧАСТЬ
    # ================================================================
    _add_paragraph(
        word_doc,
        f'Инспекция государственного жилищного надзора Волгоградской области '
        f'в соответствии со ст. 20 Жилищного кодекса Российской Федерации, '
        f'Федеральным законом от 31.07.2020 № 248-ФЗ «О государственном контроле (надзоре) '
        f'и муниципальном контроле в Российской Федерации» уведомляет Вас о том, что:',
        size=14, first_line_indent=1.25, space_after=6
    )

    _add_paragraph(
        word_doc,
        f'в период с {start_date.strftime("%d")} {_month_genitive(start_date.month)} '
        f'по {end_date.strftime("%d")} {_month_genitive(end_date.month)} {end_date.year} г.',
        bold=True, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=6
    )

    _add_paragraph(
        word_doc,
        f'будет проведена проверка соблюдения обязательных требований '
        f'к содержанию и текущему ремонту общего имущества многоквартирного дома, '
        f'расположенного по адресу: {doc_obj.address}.',
        size=14, first_line_indent=1.25, space_after=6
    )

    # ================================================================
    # ОСНОВАНИЕ
    # ================================================================
    _add_paragraph(
        word_doc,
        f'Основание проведения проверки: приказ (распоряжение) руководителя Инспекции '
        f'государственного жилищного надзора Волгоградской области '
        f'Валерии Александровны Кроман '
        f'от «____» _____________ {start_date.year} г. № ________.',
        size=14, first_line_indent=1.25, space_after=6
    )

    if doc_obj.violation:
        violation = doc_obj.violation
        violation_time = timezone.localtime(violation.created_at)
        
        # Получаем данные заявителя из нарушения (скопированы из обращения)
        applicant_name = violation.applicant_name or 'гражданина'
        application_date = violation.application_date
        
        # Формируем текст с данными из обращения
        if application_date:
            application_date_str = application_date.strftime('%d.%m.%Y')
            _add_paragraph(
                word_doc,
                f'Проверка проводится в связи с обращением гражданина {applicant_name} '
                f'(вх. от {application_date_str} г.) '
                f'по факту нарушения: {violation.type_of_violation}.',
                size=14, first_line_indent=1.25, space_after=6
            )
        else:
            _add_paragraph(
                word_doc,
                f'Проверка проводится в связи с обращением {applicant_name} '
                f'по факту нарушения: {violation.type_of_violation}.',
                size=14, first_line_indent=1.25, space_after=6
            )

    # ================================================================
    # ТРЕБОВАНИЯ К ПРОВЕРЯЕМОМУ ЛИЦУ
    # ================================================================
    _add_paragraph(
        word_doc,
        'В соответствии с требованиями действующего законодательства просим:',
        size=14, first_line_indent=1.25, space_after=4
    )

    _add_paragraph(
        word_doc,
        '1. Обеспечить присутствие уполномоченного представителя '
        'в указанный период по адресу проведения проверки.',
        size=14, first_line_indent=1.25, space_after=2
    )

    _add_paragraph(
        word_doc,
        '2. Подготовить и представить проверяющему следующие документы:\n'
        '   — договор управления многоквартирным домом;\n'
        '   — акты выполненных работ по содержанию и текущему ремонту;\n'
        '   — техническую документацию на многоквартирный дом;\n'
        '   — журнал регистрации заявок.',
        size=14, first_line_indent=1.25, space_after=6
    )

    _add_paragraph(
        word_doc,
        'В случае невозможности присутствия уполномоченного представителя '
        'просим уведомить Инспекцию не позднее чем за 1 (один) рабочий день '
        'до начала проведения проверки по телефону: (8442) 35-21-50.',
        size=14, first_line_indent=1.25, space_after=6
    )

    _add_empty_line(word_doc, 2)

    # ================================================================
    # ПОДПИСЬ ИНСПЕКТОРА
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

    _add_empty_line(word_doc, 2)

    # ================================================================
    # ОТМЕТКА О ПОЛУЧЕНИИ
    # ================================================================
    _add_paragraph(word_doc, 'Уведомление получил(а):', bold=True, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=8)

    sig2 = word_doc.add_table(rows=2, cols=3)
    sig2.alignment = WD_TABLE_ALIGNMENT.CENTER
    sig2.columns[0].width = Cm(5)
    sig2.columns[1].width = Cm(5)
    sig2.columns[2].width = Cm(5.5)
    _remove_cell_borders(sig2)

    _fill_sig_cell(sig2.cell(0, 0), '________________')
    _fill_sig_cell(sig2.cell(0, 1), '________________', WD_ALIGN_PARAGRAPH.CENTER)
    _fill_sig_cell(sig2.cell(0, 2), '/                                  /', WD_ALIGN_PARAGRAPH.CENTER)
    _fill_sig_cell(sig2.cell(1, 0), '(должность)', WD_ALIGN_PARAGRAPH.CENTER, size=9)
    _fill_sig_cell(sig2.cell(1, 1), '(подпись)', WD_ALIGN_PARAGRAPH.CENTER, size=9)
    _fill_sig_cell(sig2.cell(1, 2), '(расшифровка)', WD_ALIGN_PARAGRAPH.CENTER, size=9)

    _add_empty_line(word_doc)

    _add_paragraph(
        word_doc,
        '«____» ________________ 20___ г.',
        size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=0
    )

    # === ОТПРАВКА ===
    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )
    response['Content-Disposition'] = f'attachment; filename="uvedomlenie_{doc_obj.number}.docx"'
    word_doc.save(response)
    return response