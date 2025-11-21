import numpy as np
from rich.console import Console
from rich.table import Table
import re
import pandas as pd

# Загружаем файл
df1 = pd.read_excel('1.xlsx')
df2 = pd.read_excel('2.xlsx')

mas1 = df1.values
mas2 = df2.values

# Обработка mas2 по 4 индексу
for i in range(len(mas2)):
    cell_value = str(mas2[i][4])
    if '*' not in cell_value and ',' not in cell_value:
        numbers = re.findall(r'\d+', cell_value)
        if numbers:
            mas2[i][4] = numbers[0]

mas1 = mas1[pd.DataFrame(mas1).iloc[:, 0].astype(str).values.argsort()]
mas2 = mas2[pd.DataFrame(mas2).iloc[:, 3].astype(str).values.argsort()]

# Объединение
left_cols = mas1.shape[1]
right_start = left_cols + 1
cols_count = left_cols + 1 + mas2.shape[1]
mas3 = np.full((0, cols_count), "", dtype=object)

i1, i2 = 0, 0
while i1 < len(mas1) and i2 < len(mas2):
    el1 = str(mas1[i1][0]).strip()
    el2 = str(mas2[i2][3]).strip()

    if el1 == el2:
        new_row = np.concatenate([mas1[i1], [""], mas2[i2]]).reshape(1, -1)
        mas3 = np.vstack([mas3, new_row])
        i1 += 1
        i2 += 1
    elif el1 < el2:
        new_row = np.concatenate([mas1[i1], [""], [""] * mas2.shape[1]]).reshape(1, -1)
        mas3 = np.vstack([mas3, new_row])
        i1 += 1
    else:
        new_row = np.concatenate([[""] * mas1.shape[1], [""], mas2[i2]]).reshape(1, -1)
        mas3 = np.vstack([mas3, new_row])
        i2 += 1

while i1 < len(mas1):
    new_row = np.concatenate([mas1[i1], [""], [""] * mas2.shape[1]]).reshape(1, -1)
    mas3 = np.vstack([mas3, new_row])
    i1 += 1

while i2 < len(mas2):
    new_row = np.concatenate([[""] * mas1.shape[1], [""], mas2[i2]]).reshape(1, -1)
    mas3 = np.vstack([mas3, new_row])
    i2 += 1

# Сортировка: левые без правых вверху
rows_with_left_only = []
rows_with_both_or_right = []

for i in range(len(mas3)):
    left_exists = any(str(cell).strip() != "" for cell in mas3[i][:left_cols])
    right_exists = any(str(cell).strip() != "" for cell in mas3[i][right_start:])

    if left_exists and not right_exists:
        rows_with_left_only.append(i)
    else:
        rows_with_both_or_right.append(i)

sorted_indices = rows_with_left_only + rows_with_both_or_right
mas3 = mas3[sorted_indices]

# Перемещение правых без левых вниз
rows_to_move = []
remaining_rows = []

for i in range(len(mas3)):
    if any(str(cell).strip() != "" for cell in mas3[i][right_start:]):
        right_key = str(mas3[i][right_start + 3]).strip()

        found_match = False
        for j in range(len(mas3)):
            if any(str(cell).strip() != "" for cell in mas3[j][:left_cols]):
                left_key = str(mas3[j][0]).strip()
                if left_key == right_key:
                    found_match = True
                    break

        if not found_match:
            rows_to_move.append(i)
        else:
            remaining_rows.append(i)

final_indices = [i for i in range(len(mas3)) if i not in rows_to_move] + rows_to_move
mas3 = mas3[final_indices]

# Проверка количества
excluded_rows = set()
for i in range(len(mas3)):
    if right_start + 8 < mas3.shape[1]:
        right_qty_cell = mas3[i][right_start + 8]
        try:
            float(right_qty_cell)
        except:
            excluded_rows.add(i)

# Группировка по наименованиям и сравнение количеств
grouped_data = {}
if right_start + 9 < mas3.shape[1]:
    for i in range(len(mas3)):
        if i not in excluded_rows:
            right_name = str(mas3[i][right_start + 9]).strip()
            if right_name not in grouped_data:
                grouped_data[right_name] = {'left_total': 0, 'right_total': 0, 'left_indices': [], 'right_indices': []}

            left_qty = 0
            try:
                left_qty = float(mas3[i][2])
            except:
                pass

            if any(str(cell).strip() != "" for cell in mas3[i][:left_cols]):
                grouped_data[right_name]['left_total'] += left_qty
                grouped_data[right_name]['left_indices'].append(i)

            right_qty = 0
            if right_start + 8 < mas3.shape[1]:
                try:
                    right_qty = float(mas3[i][right_start + 8])
                except:
                    pass

            if any(str(cell).strip() != "" for cell in mas3[i][right_start:]):
                grouped_data[right_name]['right_total'] += right_qty
                grouped_data[right_name]['right_indices'].append(i)

    for name, data in grouped_data.items():
        if data['left_total'] < data['right_total']:
            excluded_rows.update(data['right_indices'])

print("Обработанные группы:")
for name, data in grouped_data.items():
    print(f"Наименование: {name}")
    print(f"  Левая сумма: {data['left_total']}")
    print(f"  Правая сумма: {data['right_total']}")
    print(f"  Левые индексы: {data['left_indices']}")
    print(f"  Правые индексы: {data['right_indices']}")
    print(f"  Статус: {'Выделить правые строки' if data['left_total'] < data['right_total'] else 'OK'}")
    print()

print(f"Индексы строк для выделения: {sorted(excluded_rows)}")

# Создаем Excel файл с выделением
df = pd.DataFrame(mas3)

# Создаем writer с форматированием
with pd.ExcelWriter('3.xlsx', engine='openpyxl') as writer:
    df.to_excel(writer, index=False, sheet_name='Sheet1')

    workbook = writer.book
    worksheet = writer.sheets['Sheet1']

    from openpyxl.styles import PatternFill

    # Создаем стиль для выделения
    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

    # Выделяем строки
    for idx in excluded_rows:
        for col in range(1, len(mas3[0]) + 1):  # +1 для openpyxl индексации
            worksheet.cell(row=idx + 2, column=col).fill = yellow_fill  # +2 т.к. 1 строка заголовкиimport numpy as np
from rich.console import Console
from rich.table import Table
import re
import pandas as pd

# Загружаем файл
df1 = pd.read_excel('1.xlsx')
df2 = pd.read_excel('2.xlsx')

mas1 = df1.values
mas2 = df2.values

# Обработка mas2 по 4 индексу
for i in range(len(mas2)):
    cell_value = str(mas2[i][4])
    if '*' not in cell_value and ',' not in cell_value:
        numbers = re.findall(r'\d+', cell_value)
        if numbers:
            mas2[i][4] = numbers[0]

mas1 = mas1[pd.DataFrame(mas1).iloc[:, 0].astype(str).values.argsort()]
mas2 = mas2[pd.DataFrame(mas2).iloc[:, 3].astype(str).values.argsort()]

# Объединение
left_cols = mas1.shape[1]
right_start = left_cols + 1
cols_count = left_cols + 1 + mas2.shape[1]
mas3 = np.full((0, cols_count), "", dtype=object)

i1, i2 = 0, 0
while i1 < len(mas1) and i2 < len(mas2):
    el1 = str(mas1[i1][0]).strip()
    el2 = str(mas2[i2][3]).strip()

    if el1 == el2:
        new_row = np.concatenate([mas1[i1], [""], mas2[i2]]).reshape(1, -1)
        mas3 = np.vstack([mas3, new_row])
        i1 += 1
        i2 += 1
    elif el1 < el2:
        new_row = np.concatenate([mas1[i1], [""], [""] * mas2.shape[1]]).reshape(1, -1)
        mas3 = np.vstack([mas3, new_row])
        i1 += 1
    else:
        new_row = np.concatenate([[""] * mas1.shape[1], [""], mas2[i2]]).reshape(1, -1)
        mas3 = np.vstack([mas3, new_row])
        i2 += 1

while i1 < len(mas1):
    new_row = np.concatenate([mas1[i1], [""], [""] * mas2.shape[1]]).reshape(1, -1)
    mas3 = np.vstack([mas3, new_row])
    i1 += 1

while i2 < len(mas2):
    new_row = np.concatenate([[""] * mas1.shape[1], [""], mas2[i2]]).reshape(1, -1)
    mas3 = np.vstack([mas3, new_row])
    i2 += 1

# Сортировка: левые без правых вверху
rows_with_left_only = []
rows_with_both_or_right = []

for i in range(len(mas3)):
    left_exists = any(str(cell).strip() != "" for cell in mas3[i][:left_cols])
    right_exists = any(str(cell).strip() != "" for cell in mas3[i][right_start:])

    if left_exists and not right_exists:
        rows_with_left_only.append(i)
    else:
        rows_with_both_or_right.append(i)

sorted_indices = rows_with_left_only + rows_with_both_or_right
mas3 = mas3[sorted_indices]

# Перемещение правых без левых вниз
rows_to_move = []
remaining_rows = []

for i in range(len(mas3)):
    if any(str(cell).strip() != "" for cell in mas3[i][right_start:]):
        right_key = str(mas3[i][right_start + 3]).strip()

        found_match = False
        for j in range(len(mas3)):
            if any(str(cell).strip() != "" for cell in mas3[j][:left_cols]):
                left_key = str(mas3[j][0]).strip()
                if left_key == right_key:
                    found_match = True
                    break

        if not found_match:
            rows_to_move.append(i)
        else:
            remaining_rows.append(i)

final_indices = [i for i in range(len(mas3)) if i not in rows_to_move] + rows_to_move
mas3 = mas3[final_indices]

# После создания mas3 и перед сохранением
left_cols = mas1.shape[1]
right_start = left_cols + 1

# Создаем массив для хранения наименований, суммы левой и правой колонки
summary_data = []

unic = np.unique(mas3[:, 0])

summary_data = []

summary_data = []

# сортировка по дате
# Сортировка строк по группам (колонка 7) по дате (колонка 5)
df_mas3 = pd.DataFrame(mas3)
df_mas3.iloc[:, 5] = pd.to_datetime(df_mas3.iloc[:, 5], format='%d.%m.%Y %H:%M:%S', errors='coerce')

# Создаем группы последовательных одинаковых значений
groups = []
current_group = []
prev_name = None

for idx, row in df_mas3.iterrows():
    current_name = row.iloc[7]
    if current_name == prev_name:
        current_group.append(idx)
    else:
        if len(current_group) > 1:
            groups.append(current_group)
        current_group = [idx]
        prev_name = current_name

# Добавляем последнюю группу
if len(current_group) > 1:
    groups.append(current_group)

# Сортируем каждую группу по дате (колонка 5)
for group in groups:
    group_df = df_mas3.loc[group]
    sorted_group = group_df.sort_values(by=5)
    df_mas3.loc[group] = sorted_group.values

mas3 = df_mas3.values
# сортировка по дате

def safe_float_sum(values):
    total = 0
    for val in values:
        if val != '' and val is not None and '*' not in str(val) and ',' not in str(val):
            try:
                total += float(val)
            except:
                continue
    return total


summary_data = []

summary_data = []

for val in unic:
    # Поиск по индексу 0, суммирование индекса 3
    mask = mas3[:, 0] == val
    sum_left = safe_float_sum(mas3[mask, 2]) if np.any(mask) else 0

    # Поиск по индексу 7, суммирование индекса 8
    mask = mas3[:, 7] == val
    sum_right = safe_float_sum(mas3[mask, 8]) if np.any(mask) else 0

    summary_data.append([val, sum_left, sum_right])

print(summary_data)
# Выводим лог
print("Наименование | Сумма левой колонки | Сумма правой колонки")
for item in summary_data:
    print(f"{item[0]} {item[1]} {item[2]} ")



# Создаем Excel файл с выделением
df = pd.DataFrame(mas3)

# Создаем writer с форматированием
with pd.ExcelWriter('3.xlsx', engine='openpyxl') as writer:
    df.to_excel(writer, index=False, sheet_name='Sheet1')

    workbook = writer.book
    worksheet = writer.sheets['Sheet1']

    from openpyxl.styles import PatternFill
    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

    # Выделяем строки по индексам из summary_data
    for idx in range(len(mas3)):
        row_name = mas3[idx][0]  # Наименование в первом столбце
        for item in summary_data:
            if item[0] == row_name and item[1] < item[2]:  # Если лево < право
                for col in range(1, len(mas3[0]) + 1):
                    worksheet.cell(row=idx + 2, column=col).fill = yellow_fill
                break