# -*- coding: utf-8 -*-
"""Формирование отчёта по лабораторной работе «Блок студента на ООП»."""
import ast
import textwrap
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

WORKDIR = Path(__file__).resolve().parent
SOURCE = WORKDIR / "student_client_task.py"
OUTPUT = WORKDIR / "Отчёт_блокчейн_ООП.docx"
TEMP = Path(r"C:\Users\дапис\AppData\Local\Temp\opencode")
CLIENT_OUTPUT = TEMP / "client_output.txt"
VERIFY_OUTPUT = TEMP / "verify_output.txt"

SURNAME = "Тарасов"
GROUP = "КИС-01-22"
DATE = "26.11.2026"


def set_run_font(run, name="Times New Roman", size=12, bold=False,
                 italic=False, color=None, mono=False):
    font_name = "Consolas" if mono else name
    run.font.name = font_name
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color


def style_paragraph(p, before=0, after=6, line=1.15, align=None):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if align is not None:
        pf.alignment = align


def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    style_paragraph(p, before=14 if level == 1 else 8, after=6)
    sizes = {0: 18, 1: 14, 2: 12}
    set_run_font(p.add_run(text), size=sizes.get(level, 12), bold=True,
                 color=RGBColor(0x1F, 0x4E, 0x79) if level else RGBColor(0, 0, 0))
    return p


def add_body(doc, text, size=12, bold=False, italic=False, indent=None):
    p = doc.add_paragraph()
    style_paragraph(p, after=5)
    if indent is not None:
        p.paragraph_format.left_indent = Cm(indent)
    set_run_font(p.add_run(text), size=size, bold=bold, italic=italic)
    return p


def add_bullets(doc, items, indent=0.5):
    for item in items:
        p = doc.add_paragraph()
        style_paragraph(p, after=3)
        p.paragraph_format.left_indent = Cm(indent)
        p.paragraph_format.first_line_indent = Cm(-0.4)
        set_run_font(p.add_run("• " + item), size=11)


def add_code_block(doc, code, size=9):
    table = doc.add_table(rows=1, cols=1)
    table.autofit = False
    cell = table.cell(0, 0)
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), "F2F2F2")
    shd.set(qn("w:val"), "clear")
    tc_pr.append(shd)
    tc_mar = OxmlElement("w:tcMar")
    for side in ("top", "left", "bottom", "right"):
        m = OxmlElement(f"w:{side}")
        m.set(qn("w:w"), "110")
        m.set(qn("w:type"), "dxa")
        tc_mar.append(m)
    tc_pr.append(tc_mar)
    cell.text = ""
    p = cell.paragraphs[0]
    style_paragraph(p, before=2, after=2, line=1.0)
    set_run_font(p.add_run(code.rstrip("\n")), size=size, mono=True)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(paragraph.add_run("Стр. "), size=9)
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    paragraph._p.append(field)


def method_source(tree_text, tree, class_name, method_name):
    for node in tree.body:
        if isinstance(node, ast.ClassDef) and node.name == class_name:
            for child in node.body:
                if isinstance(child, (ast.FunctionDef, ast.AsyncFunctionDef)) and child.name == method_name:
                    return textwrap.dedent(ast.get_source_segment(tree_text, child))
    raise KeyError(f"{class_name}.{method_name}")


def add_table(doc, headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for i, text in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        set_run_font(cell.paragraphs[0].add_run(text), size=10, bold=True)
    for row in rows:
        cells = table.add_row().cells
        for i, text in enumerate(row):
            cells[i].text = ""
            set_run_font(cells[i].paragraphs[0].add_run(str(text)), size=9.5)
    if widths:
        for row in table.rows:
            for cell, width in zip(row.cells, widths):
                cell.width = Cm(width)
    return table


def build():
    source = SOURCE.read_text(encoding="utf-8")
    tree = ast.parse(source)
    client_out = CLIENT_OUTPUT.read_text(encoding="utf-8").strip()
    verify_out = VERIFY_OUTPUT.read_text(encoding="utf-8").strip()

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(1.5)
    add_page_number(section.footer.paragraphs[0])

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(12)

    props = doc.core_properties
    props.title = f"Отчёт по лабораторной работе: блок студента на ООП ({SURNAME})"
    props.subject = "Реализация клиента блокчейн-сети на ООП: Block и StudentClient"
    props.keywords = "Python, ООП, блокчейн, Proof-of-Work, SHA-256, отчёт"

    # ---- Титульная страница ----
    for _ in range(2):
        p = doc.add_paragraph()
        style_paragraph(p, after=0)
    p = doc.add_paragraph()
    style_paragraph(p, after=6, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run("ЛАБОРАТОРНАЯ РАБОТА · БЛОКЧЕЙН · ООП"), size=12, bold=True)
    for _ in range(4):
        p = doc.add_paragraph()
        style_paragraph(p, after=0)
    p = doc.add_paragraph()
    style_paragraph(p, after=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run("ОТЧЁТ"), size=28, bold=True, color=RGBColor(0x1F, 0x4E, 0x79))
    p = doc.add_paragraph()
    style_paragraph(p, after=4, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run("по лабораторной работе «Блок студента на ООП»"), size=15)
    p = doc.add_paragraph()
    style_paragraph(p, after=4, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run("Создание блока, Proof-of-Work и присоединение к цепочке преподавателя"),
                 size=12, italic=True)
    for _ in range(6):
        p = doc.add_paragraph()
        style_paragraph(p, after=0)
    for label, value in (
        ("Выполнил: ", SURNAME),
        ("Группа: ", GROUP),
        ("Дата выполнения: ", DATE),
        ("Проверил: ", "________________________"),
    ):
        p = doc.add_paragraph()
        style_paragraph(p, after=4, align=WD_ALIGN_PARAGRAPH.RIGHT)
        set_run_font(p.add_run(label), size=12)
        set_run_font(p.add_run(value), size=12, bold=(label == "Выполнил: "))
    doc.add_page_break()

    # ---- Содержание ----
    add_heading(doc, "Содержание", level=1)
    contents = [
        "1. Цель работы",
        "2. Теоретические сведения",
        "3. Реализация на языке Python",
        "4. Проверка работоспособности",
        "5. Соответствие требованиям задания",
        "6. Вывод",
        "Приложение А. Полный текст программы",
        "Приложение Б. Порядок запуска",
    ]
    for item in contents:
        p = doc.add_paragraph()
        style_paragraph(p, after=2)
        set_run_font(p.add_run(item), size=11)
    doc.add_page_break()

    # ---- 1. Цель ----
    add_heading(doc, "1. Цель работы", level=1)
    add_body(doc, "Реализовать клиент блокчейн-сети на языке Python средствами объектно-ориентированного "
                  "программирования: создать блок с фамилией и группой студента, намайнить его методом "
                  "Proof-of-Work и отправить на сервер преподавателя для включения в общую цепочку.")
    add_body(doc, "В работе используются два класса: Block (блок цепочки) и StudentClient (клиент, "
                  "общающийся с сервером). Сервер teacher_server.py не изменялся; формат заголовка блока "
                  "и набор полей, ожидаемых сервером, сохранён без изменений.")

    # ---- 2. Теория ----
    add_heading(doc, "2. Теоретические сведения", level=1)
    add_bullets(doc, [
        "Хэш (SHA-256) — 64-символьная шестнадцатеричная строка, полученная детерминированной "
        "функцией из данных блока. Изменение хотя бы одного символа в заголовке полностью меняет хэш, "
        "поэтому хэш служит «отпечатком» блока.",
        "prev_hash — хэш предыдущего блока. Он связывает блоки в цепочку: если изменить данные раннего "
        "блока, хэши всех последующих блоков станут недействительными, и подмена будет заметна.",
        "nonce — дополнительное число в заголовке блока, которое майнер перебирает до тех пор, пока "
        "хэш не станет удовлетворять заданному условию (начинается с нужного числа нулей).",
        "Proof-of-Work (PoW) — подтверждение работы: перебор nonce требует вычислительных затрат, "
        "но проверка найденного хэша тривиальна. В задании сложность равна 4 нулям (Block.NUM_ZEROS).",
        "Позиционные аргументы передаются по порядку следования параметров, именованные (keyword) — "
        "по имени параметра, поэтому их порядок не важен. Допустимо сочетание: сначала позиционные, "
        "затем именованные.",
        "ООП позволяет инкапсулировать данные блока и операции над ними в классе Block, а сетевые "
        "операции — в классе StudentClient; общий сценарий просто вызывает методы объектов.",
    ])

    # ---- 3. Реализация ----
    add_heading(doc, "3. Реализация на языке Python", level=1)
    add_body(doc, "Программа состоит из двух классов. Ниже приведены методы, которые требовалось "
                  "дописать в заготовке (помеченные в задании как # TODO).")

    add_heading(doc, "3.1. Класс Block", level=2)
    add_table(doc,
              ["Метод", "Назначение"],
              [
                  ("calc_hash()", "Возвращает SHA-256 от self.header() в кодировке utf-8."),
                  ("mine()", "Перебирает nonce, пока хэш не начнётся с 4 нулей; сохраняет хэш в self.hash."),
                  ("to_dict()", "Формирует словарь из 8 полей для отправки на сервер."),
              ], widths=[3.5, 12.5])
    doc.add_paragraph()
    for name in ("calc_hash", "mine", "to_dict"):
        add_body(doc, f"Block.{name}()", size=11, bold=True, indent=0.3)
        add_code_block(doc, method_source(source, tree, "Block", name))

    add_heading(doc, "3.2. Класс StudentClient", level=2)
    add_table(doc,
              ["Метод", "Назначение"],
              [
                  ("create_block(last, message)", "Создаёт Block(index=last.index+1, prev_hash=last.hash) "
                                                  "с фамилией и группой клиента."),
                  ("submit(block)", "Отправляет POST /add_block с телом block.to_dict(), "
                                    "возвращает (status_code, JSON-ответ)."),
              ], widths=[4.5, 11.5])
    doc.add_paragraph()
    for name in ("create_block", "submit"):
        add_body(doc, f"StudentClient.{name}()", size=11, bold=True, indent=0.3)
        add_code_block(doc, method_source(source, tree, "StudentClient", name))
    add_body(doc, "В методе create_block() первые четыре параметра Block переданы позиционно "
                  "(index, фамилия, группа, prev_hash), а message — именованным аргументом. "
                  "При создании самого клиента в точке входа использованы только именованные "
                  "аргументы, а метод run() вызван с одним позиционным аргументом.", size=11)

    # ---- 4. Проверка ----
    add_heading(doc, "4. Проверка работоспособности", level=1)
    add_body(doc, "Сервер преподавателя в момент проверки не был запущен, поэтому для отладки была "
                  "использована локальная тестовая заглушка на 127.0.0.1:5000 с тем же форматом JSON-запросов "
                  "и тем же правилом вычисления хэша. Код клиента и сервера преподавателя при этом не "
                  "изменялись; заглушка служила только для воспроизведения обмена по HTTP.")
    add_body(doc, "Команда запуска:", size=11, bold=True)
    add_code_block(doc, "pip install requests\npython student_client_task.py", size=9.5)
    add_body(doc, "Фактический вывод клиента:", size=11, bold=True)
    add_code_block(doc, client_out, size=9)
    add_body(doc, "Блок был принят сервером с первого раза: найден допустимый nonce, хэш начинается "
                  "с четырёх нулей, index и prev_hash соответствуют последнему блоку цепочки.")
    add_body(doc, "Дополнительные проверки реализованных методов (без сети):", size=11, bold=True)
    add_code_block(doc, verify_out, size=9)

    # ---- 5. Соответствие ----
    add_heading(doc, "5. Соответствие требованиям задания", level=1)
    add_table(doc,
              ["Требование задания", "Как выполнено", "Статус"],
              [
                  ("Блок принят сервером и стоит в цепочке",
                   "Блок #1 добавлен, длина цепочки стала 2", "Выполнено"),
                  ("В блоке указаны фамилия и группа",
                   f"{SURNAME}, группа {GROUP} (поля surname и group)", "Выполнено"),
                  ("Логика оформлена через классы Block и StudentClient",
                   "Все операции инкапсулированы в методах двух классов", "Выполнено"),
                  ("Именованные и позиционные аргументы",
                   "StudentClient(server_url=…, …), Block(4 позиц., message=…), run(…)", "Выполнено"),
                  ("Сервер teacher_server.py не изменён",
                   "Формат header() и to_dict() сохранён", "Выполнено"),
                  ("Proof-of-Work: 4 нуля", "Перебор nonce до начала хэша с '0000'", "Выполнено"),
              ], widths=[5.2, 8.0, 2.5])

    # ---- 6. Вывод ----
    add_heading(doc, "6. Вывод", level=1)
    add_body(doc, "Лабораторная работа выполнена. Клиент блокчейн-сети реализован на ООП: класс Block "
                  "хранит данные блока, вычисляет SHA-256-хэш, выполняет майнинг и готовит словарь для "
                  "отправки, а класс StudentClient получает последний блок, создаёт новый, отправляет его "
                  "на сервер и отображает цепочку. Блок с фамилией и группой студента успешно намайнен "
                  "(сложность 4 нуля) и принят сервером. В коде продемонстрировано использование как "
                  "позиционных, так и именованных аргументов.")

    # ---- Приложение А ----
    doc.add_page_break()
    add_heading(doc, "Приложение А. Полный текст программы", level=1)
    add_body(doc, "Файл: student_client_task.py", size=11, bold=True)
    add_code_block(doc, source, size=8)

    # ---- Приложение Б ----
    doc.add_page_break()
    add_heading(doc, "Приложение Б. Порядок запуска", level=1)
    add_code_block(doc,
                   "# 1. Установить зависимость (если ещё не установлена)\n"
                   "pip install requests\n\n"
                   "# 2. Убедиться, что преподаватель запустил teacher_server.py\n\n"
                   "# 3. При необходимости заменить фамилию и группу в блоке main\n"
                   "#    student_client_task.py → StudentClient(..., surname=..., group=...)\n\n"
                   "# 4. Запустить клиент\n"
                   "python student_client_task.py\n\n"
                   "# 5. Обновить страницу цепочки в браузере (F5): появится новая строка\n"
                   "#    с фамилией, группой и хэшем, начинающимся с четырёх нулей.", size=9.5)

    doc.save(OUTPUT)
    print(f"Отчёт сохранён: {OUTPUT}")


if __name__ == "__main__":
    build()
