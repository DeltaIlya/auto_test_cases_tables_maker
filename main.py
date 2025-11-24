from docx import Document

doc = Document('input.docx')

# --- Первая таблица (как раньше) ---
table1 = doc.tables[0]

Date = table1.rows[1].cells[0].text.strip()
FIO  = table1.rows[1].cells[1].text.strip()

# --- Вторая таблица (n x 3, с разбивкой по абзацам) ---
table2 = doc.tables[1]

test_case_list = []

def cell_to_list(cell):
    # cell.text уже содержит все абзацы, склеенные через '\n'
    parts = cell.text.split('\n')
    # убираем пустые строки и пробелы по краям
    return [p.strip() for p in parts if p.strip()]

for row in table2.rows[1:]:   # пропускаем заголовок
    x1_list = cell_to_list(row.cells[0])
    x2_list = cell_to_list(row.cells[1])
    x3_list = cell_to_list(row.cells[2])
    test_case_list.append([x1_list, x2_list, x3_list])

print('Date =', Date)
print('FIO  =', FIO)
print('test_case_list =', test_case_list)

#doc.save('output.docx')