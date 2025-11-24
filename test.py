from docx import Document

Date = "01.01.2025"
FIO = "Иванов И.И."

target = "Проверка авторизации и выхода пользователя"

needed_data = [
    "Тестовый пользователь user1/password1",
    "Доступ к тестовому стенду"
]

needed_moves = [
    "Открыть браузер",
    "Перейти на адрес тестового стенда"
]

test_case_list = [
    ['Проверка логина',
     ['1. Открыть сайт', '2. Ввести логин/пароль'],
     'Пользователь успешно авторизован'],
    ['Проверка выхода',
     ["1. Нажать 'Выход'"],
     'Пользователь выходит из системы']
]

document = Document()


def write_lines(cell, lines):
    """lines — список строк, каждая строка отдельным абзацем."""
    for p in list(cell.paragraphs):
        p._element.getparent().remove(p._element)

    for line in lines:
        p = cell.add_paragraph()
        p.add_run(str(line))


# ---------- Таблица "Тест‑пакет" ----------
test_package_table = document.add_table(rows=3, cols=5)

test_package_table.cell(0, 0).text = f"Автор: {FIO}"
test_package_table.cell(0, 1).text = "Номер спецификации: 1234"
test_package_table.cell(0, 2).text = "Приоритет: 1"
test_package_table.cell(0, 3).text = f"Автор спецификации: {FIO}"
test_package_table.cell(0, 4).text = f"Разработчик: {FIO}"

row2_merged = test_package_table.cell(1, 0).merge(test_package_table.cell(1, 4))
row2_merged.text = f"Назначение: {target}"

row3_merged = test_package_table.cell(2, 0).merge(test_package_table.cell(2, 4))

row3_lines = (
    ["Необходимые данные:"] +
    needed_data +
    ["Предварительные действия:"] +
    needed_moves
)
write_lines(row3_merged, row3_lines)

document.add_paragraph()
document.add_paragraph()

# ---------- Таблицы тест-кейсов (7 строк, 2 столбца) ----------
for i, tc in enumerate(test_case_list, start=1):
    idea = tc[0]          # строка
    steps_lines = tc[1]   # список строк
    expected = tc[2]      # строка

    table = document.add_table(rows=7, cols=2)

    row2_merged = table.cell(1, 0).merge(table.cell(1, 1))
    row3_merged = table.cell(2, 0).merge(table.cell(2, 1))
    row5_merged = table.cell(4, 0).merge(table.cell(4, 1))

    table.cell(0, 0).text = "Приоритет 1"
    table.cell(0, 1).text = str(i)

    # Идея: строка
    write_lines(row2_merged, [f"Идея: {idea}"])

    row3_merged.text = "История изменений"

    table.cell(3, 0).text = f"Дата создания: {Date} {FIO}"
    table.cell(3, 1).text = "Инициализация теста"

    row5_merged.text = "Выполнение"

    table.cell(5, 0).text = "Описание действий"
    table.cell(5, 1).text = "Ожидаемый результат"

    write_lines(table.cell(6, 0), steps_lines)
    write_lines(table.cell(6, 1), [expected])

    document.add_paragraph()
    document.add_paragraph()

# ---------- Таблицы отчётов (7 строк, 3 столбца) ----------
for i, tc in enumerate(test_case_list, start=1):
    idea = tc[0]          # строка
    steps_lines = tc[1]   # список строк
    expected = tc[2]      # строка

    table = document.add_table(rows=7, cols=3)

    r1_23_merged = table.cell(0, 1).merge(table.cell(0, 2))
    r2_merged = table.cell(1, 0).merge(table.cell(1, 2))
    r3_12_merged = table.cell(2, 0).merge(table.cell(2, 1))
    r5_merged = table.cell(4, 0).merge(table.cell(4, 2))

    table.cell(0, 0).text = "Приоритет 1"
    r1_23_merged.text = str(i)

    # Идея: строка
    write_lines(r2_merged, [f"Идея: {idea}"])

    r3_12_merged.text = "История изменений"
    table.cell(2, 2).text = "Статус тестирования"

    table.cell(3, 0).text = f"Дата создания: {Date} {FIO}"
    table.cell(3, 1).text = "Инициализация теста"
    table.cell(3, 2).text = "Положительный"

    r5_merged.text = "Выполнение"

    table.cell(5, 0).text = "Описание действий"
    table.cell(5, 1).text = "Ожидаемый результат"
    table.cell(5, 2).text = "Фактический результат"

    write_lines(table.cell(6, 0), steps_lines)
    write_lines(table.cell(6, 1), [expected])
    write_lines(table.cell(6, 2), [expected])

    document.add_paragraph()
    document.add_paragraph()

document.save("test_cases_and_reports.docx")