from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from typing import Iterable, Sequence
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt
from docx.text.paragraph import Paragraph

ROOT = Path(__file__).resolve().parent.parent
MATERIALS = Path(__file__).resolve().parent
TEMPLATE = ROOT / "Отчет_ЛР6_Вариант_4_PasswordStrengthChecker.docx"
OUTPUT = ROOT / "Отчет_ЛР7_Вариант_4_Анализ_качества_кода.docx"
FIG = MATERIALS / "Иллюстрации"


def set_run_font(run, name="Times New Roman", size=14, bold=None, italic=None):
    run.font.name = name
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qn(f"w:{key}"), name)


def replace_paragraph(paragraph, text, *, size=14, bold=None, italic=None, align=None):
    paragraph.clear()
    run = paragraph.add_run(text)
    set_run_font(run, size=size, bold=bold, italic=italic)
    if align is not None:
        paragraph.alignment = align
    return paragraph


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_table_borders(table, color="7F8C93", size="6"):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = qn(f"w:{edge}")
        el = borders.find(tag)
        if el is None:
            el = OxmlElement(f"w:{edge}")
            borders.append(el)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), size)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def set_cell_text(cell, text, *, bold=False, size=11, color=None, align=WD_ALIGN_PARAGRAPH.LEFT, mono=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.left_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = Pt(18)
    r = p.add_run(str(text))
    set_run_font(r, name="Consolas" if mono else "Times New Roman", size=size, bold=bold)
    if color:
        r.font.color.rgb = __import__("docx").shared.RGBColor.from_string(color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    return p


def add_table(doc, headers: Sequence[str], rows: Sequence[Sequence[str]], widths_cm: Sequence[float] | None = None, *, font_size=12):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    for j, text in enumerate(headers):
        set_cell_text(hdr.cells[j], text, bold=True, size=font_size, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_shading(hdr.cells[j], "DDE7EC")
    for row in rows:
        cells = table.add_row().cells
        for j, value in enumerate(row):
            set_cell_text(cells[j], value, size=font_size)
    if widths_cm:
        for row in table.rows:
            for j, width in enumerate(widths_cm):
                row.cells[j].width = Cm(width)
                row.cells[j]._tc.tcPr.append(OxmlElement("w:noWrap")) if False else None
    # Avoid splitting compact rows over page boundaries.
    for row in table.rows:
        tr_pr = row._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        tr_pr.append(cant)
    return table


def add_body(doc, text, *, bold_prefix: str | None = None, first_line=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=14):
    p = doc.add_paragraph(style="Normal")
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(1.25) if first_line else Cm(0)
    pf.left_indent = Cm(0)
    pf.right_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.15
    if bold_prefix and text.startswith(bold_prefix):
        r1 = p.add_run(bold_prefix)
        set_run_font(r1, size=size, bold=True)
        r2 = p.add_run(text[len(bold_prefix):])
        set_run_font(r2, size=size)
    else:
        r = p.add_run(text)
        set_run_font(r, size=size)
    return p


def add_heading1(doc, text):
    p = doc.add_paragraph(style="Heading 1")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.left_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(12)
    pf.line_spacing = 1.15
    pf.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, size=14, bold=True)
    return p


def add_heading2(doc, text):
    p = doc.add_paragraph(style="Heading 2")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0.75)
    pf.space_before = Pt(8)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.15
    pf.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, size=14, bold=True)
    return p


def add_label(doc, text, *, align=WD_ALIGN_PARAGRAPH.LEFT, size=12, bold=False):
    p = doc.add_paragraph(style="Normal")
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.left_indent = Cm(0)
    pf.space_before = Pt(4)
    pf.space_after = Pt(4)
    pf.line_spacing = 1.0
    r = p.add_run(text)
    set_run_font(r, size=size, bold=bold)
    return p


def add_figure(doc, path: Path, caption: str, width_cm=15.8):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(3)
    pf.space_after = Pt(1)
    pf.line_spacing = 1.0
    p.add_run().add_picture(str(path), width=Cm(width_cm))
    cap = doc.add_paragraph(style="Normal")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cpf = cap.paragraph_format
    cpf.first_line_indent = Cm(0)
    cpf.space_before = Pt(0)
    cpf.space_after = Pt(6)
    cpf.line_spacing = 1.0
    cr = cap.add_run(caption)
    set_run_font(cr, size=12)
    return p, cap


def add_code_block(doc, title, code, *, font_size=8):
    add_label(doc, title, align=WD_ALIGN_PARAGRAPH.LEFT, size=12)
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.columns[0].width = Cm(16.0)
    cell = table.cell(0, 0)
    cell.width = Cm(16.0)
    set_cell_shading(cell, "F2F2F2")
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.left_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    lines = code.rstrip().splitlines()
    for i, line in enumerate(lines):
        r = p.add_run(line)
        set_run_font(r, name="Consolas", size=font_size)
        if i < len(lines) - 1:
            r.add_break()
    set_table_borders(table, color="C4C4C4", size="4")
    return table


def add_page_break(doc):
    doc.add_page_break()


def insert_toc_line_before(page_break_paragraph, template_paragraph, text):
    el = deepcopy(template_paragraph._p)
    page_break_paragraph._p.addprevious(el)
    p = Paragraph(el, page_break_paragraph._parent)
    p.text = text
    p.paragraph_format.tab_stops.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.first_line_indent = Cm(0.65) if text.startswith(("1.", "2.")) else Cm(0)
    for run in p.runs:
        set_run_font(run, size=14)
    return p


def configure_document(doc):
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(1.5)
    section.header_distance = Cm(1.27)
    section.footer_distance = Cm(1.27)
    section.different_first_page_header_footer = True
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(14)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.15
    # Keep the page number in the same centered footer as the supplied template.
    doc.core_properties.title = "Отчёт по лабораторной работе №7, вариант 4"
    doc.core_properties.subject = "Анализ качества кода с использованием SonarQube"
    doc.core_properties.author = ""
    doc.core_properties.keywords = "лабораторная работа, SonarQube, покрытие кода, xUnit, NUnit"


def prune_unused_images(docx_path: Path):
    """Remove template screenshots that no longer have a reference in document.xml."""
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    doc_rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    with ZipFile(docx_path, "r") as source:
        files = {name: source.read(name) for name in source.namelist()}
    document = etree.fromstring(files["word/document.xml"])
    used_ids = set(document.xpath(".//a:blip/@r:embed", namespaces={"a": "http://schemas.openxmlformats.org/drawingml/2006/main", "r": doc_rel_ns}))
    rels = etree.fromstring(files["word/_rels/document.xml.rels"])
    removed_targets = set()
    for rel in list(rels):
        if rel.get("Type", "").endswith("/image") and rel.get("Id") not in used_ids:
            removed_targets.add("word/" + rel.get("Target", "").lstrip("/"))
            rels.remove(rel)
    files["word/_rels/document.xml.rels"] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)
    tmp = docx_path.with_suffix(".tmp.docx")
    with ZipFile(tmp, "w", compression=ZIP_DEFLATED) as target:
        for name, data in files.items():
            if name not in removed_targets:
                target.writestr(name, data)
    tmp.replace(docx_path)


def build_report():
    if not TEMPLATE.exists():
        raise FileNotFoundError(f"Не найден шаблон: {TEMPLATE}")
    doc = Document(TEMPLATE)
    configure_document(doc)

    # Keep the template cover and its blank student fields, changing only lab-specific text.
    p = doc.paragraphs
    replace_paragraph(p[11], "по лабораторной работе №7", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    replace_paragraph(p[15], "на тему: «Анализ качества кода с использованием ReSharper и SonarQube»", align=WD_ALIGN_PARAGRAPH.CENTER)
    replace_paragraph(p[17], "Вариант 4", align=WD_ALIGN_PARAGRAPH.CENTER)

    # Manual table of contents follows the same layout as the Lab 6 example.
    toc = [
        "ВВЕДЕНИЕ\t3",
        "ГЛАВА 1 ТЕОРЕТИЧЕСКИЕ СВЕДЕНИЯ\t4",
        "1.1 Статический анализ качества кода\t4",
        "1.2 SonarQube и анализ C#-проекта\t4",
        "1.3 Покрытие кода тестами\t5",
        "1.4 Тестовые фреймворки xUnit и NUnit\t5",
        "ГЛАВА 2 ПРАКТИЧЕСКАЯ ЧАСТЬ\t6",
        "2.1 Структура исходного проекта\t6",
        "2.2 Исходное состояние покрытия\t7",
        "2.3 Расширение набора тестов\t8",
        "2.4 Повторный анализ в SonarQube\t9",
        "2.5 Сравнение результатов\t10",
        "ЗАКЛЮЧЕНИЕ\t11",
        "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\t12",
        "ПРИЛОЖЕНИЕ А\t13",
    ]
    page_break_paragraph = doc.paragraphs[50]
    toc_template = doc.paragraphs[36]
    # Replace existing TOC rows 36..48 and the blank row 49.
    existing = doc.paragraphs[36:50]
    for i, text in enumerate(toc[:len(existing)]):
        replace_paragraph(existing[i], text, size=14)
        existing[i].paragraph_format.space_after = Pt(2)
        existing[i].paragraph_format.tab_stops.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        existing[i].paragraph_format.first_line_indent = Cm(0.65) if text.startswith(("1.", "2.")) else Cm(0)
    for text in toc[len(existing):]:
        insert_toc_line_before(page_break_paragraph, toc_template, text)

    # Remove the old Lab 6 body after the retained page break; keep document section properties.
    body = doc._element.body
    found = False
    for child in list(body):
        if child is page_break_paragraph._p:
            found = True
            continue
        if found and child.tag != qn("w:sectPr"):
            body.remove(child)

    # Introduction, starts on the third page after cover and contents.
    add_heading1(doc, "ВВЕДЕНИЕ")
    add_body(doc, "Тема: анализ качества кода с использованием ReSharper и SonarQube.", bold_prefix="Тема:")
    add_body(doc, "Цель работы: изучить статический анализ программного кода и метрики качества, научиться подключать анализ проекта на C# к SonarQube, передавать в систему отчёт о покрытии тестами, расширить тестовый набор и сопоставить результаты до и после изменений.", bold_prefix="Цель работы:")
    add_body(doc, "Задание варианта 4: взять проект из лабораторной работы №6, проанализировать его с помощью SonarQube, обратить внимание на показатель Coverage, добавить тесты для увеличения покрытия, сравнить отчёты «до» и «после» и сделать вывод о влиянии тестов на оценку качества проекта.")
    add_body(doc, "В качестве исходного примера выбран проект MyApp6 с классом PasswordStrengthChecker и тестовыми проектами xUnit и NUnit. Класс проверяет минимальную длину пароля, наличие цифр, заглавных и строчных букв; интерфейс IPasswordAuditLogger используется для аудита результата.")
    add_body(doc, "Задачи работы:", bold_prefix="Задачи работы:")
    for item in [
        "1) рассмотреть назначение статического анализа, SonarQube и показателя покрытия кода;",
        "2) подготовить структуру проекта и исходный набор проверок;",
        "3) добавить граничные тесты и проверки взаимодействия с mock-объектом;",
        "4) описать получение отчёта покрытия и импорт его в SonarQube;",
        "5) сравнить демонстрационные показатели, сформулировать выводы и ограничения метрики.",
    ]:
        add_body(doc, item)
    add_body(doc, "Примечание о достоверности: в среде подготовки отсутствуют .NET SDK и работающий сервер SonarQube, поэтому настоящий тестовый прогон и сканирование здесь не выполнялись. Иллюстрации 2.1–2.5 являются созданными демонстрационными макетами, а числовые значения покрытия — условным примером. В каталоге материалов приложен исходный проект и сценарий для получения фактического результата; перед сдачей следует заменить демонстрационные значения и изображения реальными данными.")

    add_page_break(doc)
    add_heading1(doc, "ГЛАВА 1 ТЕОРЕТИЧЕСКИЕ СВЕДЕНИЯ")
    add_heading2(doc, "1.1 Статический анализ качества кода")
    add_body(doc, "Статический анализ — проверка исходного кода без запуска программы. Анализатор изучает структуру и зависимости проекта, применяет правила к исходным файлам и сообщает о потенциальных дефектах, уязвимых конструкциях, нарушениях стиля и признаках, затрудняющих сопровождение. В отличие от тестов, статический анализ не подтверждает корректность всех сценариев выполнения, а тесты, в свою очередь, не проверяют автоматически все стилистические и архитектурные правила.")
    add_body(doc, "К средствам контроля качества относятся анализаторы компилятора, ReSharper, SonarQube и другие инструменты. Типичные категории результатов — Bugs (потенциальные ошибки), Vulnerabilities (уязвимости), Code Smells (проблемы сопровождаемости), Duplications (дублирование) и Coverage (покрытие тестами). Набор и доступность отдельных показателей зависят от конфигурации сервера, языка, версии анализатора и переданных отчётов.")
    add_heading2(doc, "1.2 SonarQube и анализ C#-проекта")
    add_body(doc, "SonarQube — платформа статического анализа, которая принимает результаты сборки и анализа, группирует замечания по проекту и показывает их в веб-интерфейсе. Для .NET используется SonarScanner for .NET: команда begin подготавливает контекст анализа, затем выполняется сборка и тесты, а команда end отправляет результаты на сервер. В интерфейсе можно просмотреть качество проекта, список проблем, историю анализа и состояние Quality Gate.")
    add_body(doc, "Покрытие для C# обычно рассчитывается средством измерения покрытия, например Coverlet, а затем импортируется в SonarQube из отчёта OpenCover. Поэтому один только запуск сканера без корректно созданного и указанного файла покрытия может показать пустое значение Coverage. Путь к отчёту задаётся параметром sonar.cs.opencover.reportsPaths [2; 3; 4].")
    add_heading2(doc, "1.3 Покрытие кода тестами")
    add_body(doc, "Покрытие строк показывает долю исполняемых строк, пройденных во время тестов. В упрощённом виде показатель можно записать как C = Lвып / Lвсего × 100 %, где Lвып — число выполненных строк, а Lвсего — число строк, учитываемых инструментом. Покрытие ветвей дополнительно отражает, были ли проверены альтернативные исходы условий, например успешная и отклонённая проверка пароля.")
    add_body(doc, "Высокое покрытие повышает вероятность того, что ключевые пути программы были проверены, но само по себе не доказывает правильность тестов. Тест может выполнить строку и не содержать содержательной проверки результата. Поэтому вместе с покрытием рассматривают имена сценариев, входные данные, ожидаемые значения и проверки взаимодействия с зависимостями.")
    add_heading2(doc, "1.4 Тестовые фреймворки xUnit и NUnit")
    add_body(doc, "xUnit и NUnit позволяют создавать автоматизированные тесты для .NET и запускать их командой dotnet test. В xUnit обычные тесты отмечаются атрибутом Fact, параметризованные — Theory и InlineData; в NUnit используются Test и TestCase. Повторяющиеся входные данные удобно оформлять параметризованными тестами, чтобы один метод проверял несколько классов граничных значений.")
    add_body(doc, "Для проверки обращения к внешней зависимости применяется mock-объект. В рассматриваемом примере Moq заменяет IPasswordAuditLogger и позволяет проверить, что метод LogCheck вызван один раз с ожидаемым контекстом и результатом. Это даёт возможность тестировать аудит без записи в настоящий журнал [5; 6].")

    add_page_break(doc)
    add_heading1(doc, "ГЛАВА 2 ПРАКТИЧЕСКАЯ ЧАСТЬ")
    add_heading2(doc, "2.1 Структура исходного проекта")
    add_body(doc, "Решение PasswordStrengthQualityDemo повторяет структуру примера из лабораторной работы №6. Библиотека MyApp6 содержит интерфейс IPasswordAuditLogger и класс PasswordStrengthChecker. Проекты MyApp.xUnitTests и MyApp.NUnitTests ссылаются на библиотеку, используют Moq и выполняют проверки одного и того же поведения.")
    add_label(doc, "Таблица 2.1 – Состав решения", align=WD_ALIGN_PARAGRAPH.LEFT, size=12)
    add_table(doc,
        ["Компонент", "Назначение"],
        [
            ["MyApp6", "Реализация проверки пароля и необязательного аудита"],
            ["MyApp.xUnitTests", "Проверки Fact/Theory, параметризованные случаи и Moq"],
            ["MyApp.NUnitTests", "Эквивалентные проверки Test/TestCase и Moq"],
            ["Coverlet + SonarScanner", "Сбор отчёта покрытия и его импорт в анализатор"],
        ],
        [4.4, 11.6], font_size=12)
    add_figure(doc, FIG / "Рисунок_2_1_Структура_проекта.png", "Рисунок 2.1 – Структура решения и тестируемый компонент (демонстрационная визуализация)", width_cm=15.6)
    add_body(doc, "На рисунке 2.1 показана схема файлов проекта и фрагмент проверяемого класса. Условные изображения имеют пометку «не является скриншотом фактического запуска» и предназначены для пояснения состава решения.")

    add_page_break(doc)
    add_heading2(doc, "2.2 Исходное состояние покрытия")
    add_body(doc, "Для демонстрационного сравнения исходное состояние задано минимальным набором smoke-тестов: в каждом тестовом проекте проверяются один сильный пароль и один пароль короче минимальной длины. Всего это четыре запуска (два в xUnit и два в NUnit). Такой набор подтверждает базовые сценарии, но не проверяет все отдельные условия метода.")
    add_body(doc, "Непроверенными остаются обработка null и пустой строки, отсутствие цифры, отсутствие заглавной или строчной буквы, а также вызов интерфейса аудита через mock-объект. Для наглядности в макете исходного отчёта принято около 55 % покрытия строк и около 50 % покрытия ветвей. Эти значения не получены фактическим сканированием и не должны трактоваться как результат SonarQube.")
    add_label(doc, "Таблица 2.2 – Исходные показатели покрытия (условная модель)", align=WD_ALIGN_PARAGRAPH.LEFT, size=12)
    add_table(doc,
        ["Показатель", "До расширения", "Пояснение"],
        [
            ["Тестовые запуски", "4", "По два базовых теста в каждом проекте"],
            ["Покрытие строк", "≈55 %", "Условное демонстрационное значение"],
            ["Покрытие ветвей", "≈50 %", "Часть отказов не проверена"],
            ["Недостающие группы", "5", "Граничные случаи и взаимодействие с аудитом"],
        ],
        [4.0, 3.1, 8.9], font_size=12)
    add_figure(doc, FIG / "Рисунок_2_2_Исходное_покрытие.png", "Рисунок 2.2 – Макет исходного состояния тестового покрытия (данные условные)", width_cm=15.6)

    add_page_break(doc)
    add_heading2(doc, "2.3 Расширение набора тестов")
    add_body(doc, "В расширенный набор включены граничные и отрицательные сценарии, соответствующие требованиям варианта 4: null, пустая строка, длина меньше восьми символов, отсутствие цифры, заглавной или строчной буквы. Дополнительно xUnit проверяет регистрацию успешного результата, а NUnit — регистрацию отклонённого пароля. Для аудита используется mock-объект Moq.")
    add_body(doc, "В каждом тестовом проекте предусмотрено восемь запусков: один успешный случай, шесть значений параметризованной проверки и одна проверка аудита. Таким образом, итоговый набор содержит 16 запусков. По отношению к исходным четырём smoke-тестам добавлено 12 запусков. Таблица 2.3 описывает общую матрицу сценариев.")
    add_label(doc, "Таблица 2.3 – Матрица тестовых сценариев", align=WD_ALIGN_PARAGRAPH.LEFT, size=12)
    add_table(doc,
        ["Сценарий", "Ожидаемый результат", "Покрытие"],
        [
            ["StrongPass1", "true", "Успешная проверка"],
            ["null и пустая строка", "false", "Некорректный ввод"],
            ["Ab1!", "false", "Недостаточная длина"],
            ["NoDigitPass!", "false", "Нет цифры"],
            ["nouppercase1!", "false", "Нет заглавной буквы"],
            ["NOLOWERCASE1!", "false", "Нет строчной буквы"],
            ["LogCheck: xUnit true / NUnit false", "один вызов", "Взаимодействие с mock"],
        ],
        [5.4, 4.0, 6.6], font_size=12)
    add_figure(doc, FIG / "Рисунок_2_3_Матрица_тестов.png", "Рисунок 2.3 – Матрица расширенных тестов (ожидаемые результаты, демонстрационный макет)", width_cm=15.6)

    add_page_break(doc)
    add_heading2(doc, "2.4 Повторный анализ в SonarQube")
    add_body(doc, "Для фактического анализа сначала создаётся локальный экземпляр SonarQube и устанавливается SonarScanner for .NET. Затем сканер переводится в режим begin, выполняются сборка и тесты с Coverlet, а команда end передаёт результаты на сервер. В этой подготовленной среде команды не запускались; приведённый сценарий воспроизводит шаги при наличии .NET SDK и настроенного сервера.")
    slash = chr(92)
    sonar_commands = "\n".join([
        'dotnet sonarscanner begin /k:"MyApp6" ' + slash,
        '  /d:sonar.host.url="http://localhost:9000" ' + slash,
        '  /d:sonar.token="$SONAR_TOKEN" ' + slash,
        '  /d:sonar.cs.opencover.reportsPaths="**/coverage.opencover.xml"',
        "",
        'dotnet test PasswordStrengthQualityDemo.sln ' + slash,
        '  --collect:"XPlat Code Coverage" ' + slash,
        '  -- DataCollectionRunSettings.DataCollectors.DataCollector.Configuration.Format=opencover',
        "",
        'dotnet sonarscanner end /d:sonar.token="$SONAR_TOKEN"',
    ])
    add_code_block(doc, "Листинг 1 – Пример последовательности анализа (токен хранится в переменной окружения)", sonar_commands, font_size=8)
    add_body(doc, "В демонстрационной модели после расширения тестов предполагается покрытие строк и ветвей 100 %, поскольку матрица проходит все исходы проверок и оба состояния аудит-логгера. Фактические проценты следует брать из отчёта Coverlet и карточки проекта SonarQube после локального запуска; процент покрытия не является автоматической оценкой корректности программы.")
    add_figure(doc, FIG / "Рисунок_2_4_Итоговое_покрытие.png", "Рисунок 2.4 – Макет ожидаемого покрытия после расширения тестов (не результат реального сканирования)", width_cm=15.6)

    add_page_break(doc)
    add_heading2(doc, "2.5 Сравнение результатов")
    add_body(doc, "Сопоставление демонстрационных состояний показывает, что добавление тестов увеличивает долю проверенных путей. В таблице 2.4 приведены условные значения, использованные в иллюстрациях. Числа 55 %, 50 % и 100 % предназначены для объяснения принципа сравнения, а не для подтверждения реально выполненного запуска.")
    add_label(doc, "Таблица 2.4 – Сравнение условных показателей до и после", align=WD_ALIGN_PARAGRAPH.LEFT, size=12)
    add_table(doc,
        ["Показатель", "До", "После", "Изменение"],
        [
            ["Запуски тестов", "4", "16", "+12"],
            ["Покрытие строк", "≈55 %", "≈100 %", "+45 п. п."],
            ["Покрытие ветвей", "≈50 %", "≈100 %", "+50 п. п."],
            ["Непроверенные группы сценариев", "5", "0*", "Проверены в модели"],
        ],
        [4.3, 2.7, 3.0, 6.0], font_size=12)
    add_body(doc, "* В демонстрационной модели все перечисленные группы представлены тестами. Это не означает отсутствия других дефектов. Повышение покрытия не доказывает, что тесты содержат достаточные проверки, не обнаруживает автоматически все уязвимости и не гарантирует отсутствие ошибок. Показатели Bugs, Vulnerabilities и Code Smells следует анализировать отдельно.")
    add_figure(doc, FIG / "Рисунок_2_5_Сравнение_покрытия.png", "Рисунок 2.5 – Демонстрационное сравнение покрытия строк и ветвей", width_cm=15.6)
    add_body(doc, "Для итогового отчёта после реального сканирования рекомендуется сохранить экспортированный отчёт покрытия, зафиксировать число тестовых запусков и приложить настоящие снимки интерфейса SonarQube. При расхождении с моделью следует обновить таблицу, подписи и выводы, а не подгонять фактические данные под иллюстрации.")

    add_page_break(doc)
    add_heading1(doc, "ЗАКЛЮЧЕНИЕ")
    add_body(doc, "В ходе подготовки отчёта рассмотрены статический анализ, назначение SonarQube, передача покрытия C#-проекта через отчёт OpenCover, а также особенности параметризованных тестов xUnit и NUnit и mock-объектов Moq.")
    add_body(doc, "Для варианта 4 подготовлен проект на основе PasswordStrengthChecker с двумя тестовыми проектами. Сформирована матрица из 16 ожидаемых тестовых запусков: проверка сильного пароля, граничные и отрицательные значения и регистрация результата аудита. Демонстрационная модель показывает, как дополнительные тесты могут расширить покрытие строк и ветвей.")
    add_body(doc, "Важное ограничение: в среде подготовки не было .NET SDK и запущенного SonarQube, поэтому фактические тесты и сканирование не выполнялись. Все встроенные в документ изображения помечены как учебные макеты, а числовые показатели условны. Для завершения лабораторной работы необходимо запустить проект и SonarScanner в локальной среде, заменить условные данные реальными и приложить настоящие снимки результатов.")
    add_body(doc, "Таким образом, покрытие тестами является полезным индикатором объёма проверенных путей, но должно рассматриваться совместно с качеством утверждений тестов и результатами статического анализа. Регулярная проверка помогает находить непротестированные ветви и повышает уверенность в изменениях, не заменяя анализ кода и ручную оценку.")

    add_page_break(doc)
    add_heading1(doc, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    sources = [
        "1) Лабораторная работа №7. Анализ качества кода с использованием ReSharper и SonarQube: методические указания. – Материал курса.",
        "2) Test coverage parameters [Электронный ресурс] // SonarQube Documentation. – Режим доступа: https://docs.sonarsource.com/sonarqube-server/analyzing-source-code/test-coverage/. – Дата доступа: 06.12.2026.",
        "3) SonarScanner for .NET [Электронный ресурс] // SonarSource Documentation. – Режим доступа: https://docs.sonarsource.com/sonarqube-server/analyzing-source-code/scanners/dotnet/introduction/. – Дата доступа: 06.12.2026.",
        "4) Coverlet – Cross platform code coverage for .NET [Электронный ресурс]. – Режим доступа: https://github.com/coverlet-coverage/coverlet. – Дата доступа: 06.12.2026.",
        "5) xUnit.net Documentation [Электронный ресурс]. – Режим доступа: https://xunit.net/. – Дата доступа: 06.12.2026.",
        "6) NUnit Documentation [Электронный ресурс]. – Режим доступа: https://docs.nunit.org/. – Дата доступа: 06.12.2026.",
        "7) Moq Quickstart [Электронный ресурс]. – Режим доступа: https://github.com/devlooped/moq/wiki/Quickstart. – Дата доступа: 06.12.2026.",
    ]
    for source in sources:
        add_body(doc, source, first_line=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=12)

    add_page_break(doc)
    add_heading1(doc, "ПРИЛОЖЕНИЕ А")
    add_body(doc, "Фрагмент реализации PasswordStrengthChecker, по которому строится матрица тестов. Полные файлы библиотеки и двух тестовых проектов находятся в каталоге Материалы_ЛР7/PasswordStrengthQualityDemo.", first_line=True)
    code = """public bool IsStrong(string? password, string context = \"default\")
{
    if (string.IsNullOrEmpty(password))
        return Complete(context, false);

    if (password.Length < MinLength)
        return Complete(context, false);

    if (!password.Any(char.IsDigit))
        return Complete(context, false);

    if (!password.Any(char.IsUpper))
        return Complete(context, false);

    if (!password.Any(char.IsLower))
        return Complete(context, false);

    return Complete(context, true);
}

private bool Complete(string context, bool isStrong)
{
    _logger?.LogCheck(context, isStrong);
    return isStrong;
}"""
    add_code_block(doc, "Листинг А.1 – Метод проверки пароля", code, font_size=8)
    add_body(doc, "Ожидаемые граничные значения: null, пустая строка, короткий пароль, отсутствие цифры, заглавной буквы и строчной буквы. Отдельные тесты проверяют успешную проверку и вызов LogCheck через mock-объект. Каждый тест следует запускать независимо и проверять по принципу Arrange – Act – Assert.")

    # Persist the output.
    doc.save(OUTPUT)
    prune_unused_images(OUTPUT)
    print(f"Saved {OUTPUT}")


if __name__ == "__main__":
    build_report()
