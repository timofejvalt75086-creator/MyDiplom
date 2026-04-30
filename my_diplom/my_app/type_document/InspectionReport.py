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
    """Убирает все границы у ячеек таблицы."""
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


def download_inspection_report_word(request, doc_id):
    doc_obj = get_object_or_404(document, id=doc_id, document_type='inspection_report')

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
        'e-mail: volga_gzhi@volganet.ru.',
        size=10, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=6
    )

    # ================================================================
    # ДАТА / НОМЕР / ГОРОД (таблица без границ)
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

    _add_empty_line(word_doc, 2)

    # ================================================================
    # ЗАГОЛОВОК
    # ================================================================
    _add_paragraph(word_doc, 'АКТ ПРОВЕРКИ', bold=True, size=16, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)

    _add_paragraph(
        word_doc,
        'органом государственного жилищного надзора\nсоблюдения обязательных требований',
        size=12, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=6
    )

    _add_empty_line(word_doc)

    # ================================================================
    # ПРЕАМБУЛА
    # ================================================================
    if doc_obj.violation:
        inspection_date = timezone.localtime(doc_obj.violation.created_at)
    else:
        inspection_date = local_time

    _add_paragraph(
        word_doc,
        f'{inspection_date.strftime("%d")} {_month_genitive(inspection_date.month)} {inspection_date.year} г.',
        size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=6
    )

    _add_paragraph(
        word_doc,
        f'Место проведения проверки: {doc_obj.address}',
        size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=6
    )

    _add_paragraph(
        word_doc,
        f'Проверка проведена: инспектором Инспекции государственного жилищного надзора '
        f'Волгоградской области {inspector_name}.',
        size=14, first_line_indent=1.25, space_after=4
    )

    # ================================================================
    # ОСНОВНАЯ ЧАСТЬ
    # ================================================================
    if doc_obj.violation:
        violation = doc_obj.violation
        violation_time = timezone.localtime(violation.created_at)
        uk_name = violation.management_company or 'управляющая организация (не указана)'
        
        # Получаем данные заявителя из нарушения (скопированы из обращения)
        applicant_name = violation.applicant_name or 'гражданина'
        application_date = violation.application_date
        
        _add_paragraph(
            word_doc,
            f'Проверка проведена в отношении управляющей компании: {uk_name}.',
            size=14, first_line_indent=1.25, space_after=4
        )

        # Формируем текст с данными из обращения
        if application_date:
            application_date_str = application_date.strftime('%d.%m.%Y')
            _add_paragraph(
                word_doc,
                f'Основание проведения проверки: обращение гражданина {applicant_name} (вх. от '
                f'{application_date_str} г.), '
                f'приказ (распоряжение) руководителя Инспекции государственного жилищного надзора '
                f'Волгоградской области Валерии Александровны Кроман.',
                size=14, first_line_indent=1.25, space_after=6
            )
        else:
            _add_paragraph(
                word_doc,
                f'Основание проведения проверки: обращение {applicant_name}, '
                f'приказ (распоряжение) руководителя Инспекции государственного жилищного надзора '
                f'Волгоградской области Валерии Александровны Кроман.',
                size=14, first_line_indent=1.25, space_after=6
            )

        _add_paragraph(word_doc, 'В ходе проверки установлено:', bold=True, size=14, first_line_indent=1.25, space_after=4)

        _add_paragraph(
            word_doc,
            f'1. По адресу: {doc_obj.address} выявлено нарушение обязательных требований — '
            f'{violation.type_of_violation}.',
            size=14, first_line_indent=1.25, space_after=2
        )

        _add_paragraph(
            word_doc,
            '2. Указанное нарушение является нарушением лицензионных требований, '
            'предъявляемых к управлению многоквартирным домом '
            '(пп. «б» п. 3 Положения о лицензировании предпринимательской деятельности '
            'по управлению многоквартирными домами, утв. постановлением Правительства РФ '
            'от 28.10.2014 № 1110).',
            size=14, first_line_indent=1.25, space_after=2
        )

        _add_paragraph(
            word_doc,
            '3. Нарушены требования: ч. 2.3 ст. 161 Жилищного кодекса Российской Федерации, '
            'Правила содержания общего имущества в многоквартирном доме, утверждённые '
            'постановлением Правительства РФ от 13.08.2006 № 491.',
            size=14, first_line_indent=1.25, space_after=2
        )

        _add_paragraph(
            word_doc,
            '4. Факт нарушения подтверждается материалами фотофиксации (приложение к акту).',
            size=14, first_line_indent=1.25, space_after=6
        )
    else:
        _add_paragraph(
            word_doc,
            f'Проверка проведена по адресу: {doc_obj.address}.',
            size=14, first_line_indent=1.25, space_after=4
        )
        _add_paragraph(word_doc, 'В ходе проверки установлено:', bold=True, size=14, first_line_indent=1.25, space_after=4)
        _add_paragraph(
            word_doc,
            '1. Выявлены нарушения обязательных требований к содержанию '
            'и текущему ремонту общего имущества многоквартирного дома.',
            size=14, first_line_indent=1.25, space_after=6
        )
        _add_paragraph(
            word_doc,
            f'Основание проведения проверки: приказ (распоряжение) руководителя Инспекции '
            f'государственного жилищного надзора Волгоградской области '
            f'Валерии Александровны Кроман.',
            size=14, first_line_indent=1.25, space_after=6
        )

    # ================================================================
    # ПРИЛОЖЕНИЯ
    # ================================================================
    _add_paragraph(word_doc, 'Приложения:', bold=True, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=2)
    _add_paragraph(word_doc, '1. Материалы фотофиксации — на ___ л.', size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=2)
    _add_paragraph(word_doc, '2. Копия приказа (распоряжения) о проведении проверки — на ___ л.', size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=6)

    _add_empty_line(word_doc, 2)

    # ================================================================
    # ПОДПИСИ (таблица без границ)
    # ================================================================
    _add_paragraph(word_doc, 'Подписи лиц, проводивших проверку:', bold=True, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=8)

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

    # С актом ознакомлен
    _add_paragraph(word_doc, 'С актом проверки ознакомлен(а), копию акта получил(а):', bold=True, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_after=8)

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

    # === ОТПРАВКА ===
    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )
    response['Content-Disposition'] = f'attachment; filename="akt_proverki_{doc_obj.number}.docx"'
    word_doc.save(response)
    return response