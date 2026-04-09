"""
Анализ коэффициентов пролонгации
Скрипт для расчёта K1 и K2 по менеджерам и отделу за 2023 год
"""
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re

# =============================================================================
# 1. ЗАГРУЗКА ДАННЫХ
# =============================================================================
fin_df = pd.read_csv(r'C:\Users\arman\Downloads\financial_data.csv', encoding='utf-8')
prol_df = pd.read_csv(r'C:\Users\arman\Downloads\prolongations.csv', encoding='utf-8')

print(f"Загружено: financial={fin_df.shape}, prolongations={prol_df.shape}")

# =============================================================================
# 2. СПИСОК ВСЕХ МЕСЯЦЕВ (в порядке timeline)
# =============================================================================
ALL_MONTHS = [
    'Ноябрь 2022', 'Декабрь 2022',
    'Январь 2023', 'Февраль 2023', 'Март 2023', 'Апрель 2023',
    'Май 2023', 'Июнь 2023', 'Июль 2023', 'Август 2023',
    'Сентябрь 2023', 'Октябрь 2023', 'Ноябрь 2023', 'Декабрь 2023',
    'Январь 2024', 'Февраль 2024'
]
MONTH_IDX = {m: i for i, m in enumerate(ALL_MONTHS)}
MONTHS_2023 = ALL_MONTHS[2:14]  # Январь 2023 ... Декабрь 2023

# Нормализация названий месяцев в prolongations (нижний регистр → Title case)
MONTH_NORM = {
    'ноябрь': 'Ноябрь', 'декабрь': 'Декабрь', 'январь': 'Январь',
    'февраль': 'Февраль', 'март': 'Март', 'апрель': 'Апрель',
    'май': 'Май', 'июнь': 'Июнь', 'июль': 'Июль',
    'август': 'Август', 'сентябрь': 'Сентябрь', 'октябрь': 'Октябрь',
}

def normalize_month(s):
    """Нормализует строку 'ноябрь 2022' -> 'Ноябрь 2022'"""
    s = str(s).strip()
    parts = s.split()
    if len(parts) == 2:
        mn, yr = parts
        return f"{MONTH_NORM.get(mn.lower(), mn.title())} {yr}"
    return s

prol_df['month_norm'] = prol_df['month'].apply(normalize_month)

# Оставляем только месяцы из нашего диапазона
prol_df = prol_df[prol_df['month_norm'].isin(ALL_MONTHS)].copy()
print(f"Пролонгации после фильтрации: {prol_df.shape}")
print(f"Месяцы пролонгаций: {sorted(prol_df['month_norm'].unique())}")
print(f"АМ: {sorted(prol_df['AM'].unique())}")

# =============================================================================
# 3. ПАРСИНГ ЯЧЕЕК ФИНАНСОВЫХ ДАННЫХ
# =============================================================================
def parse_cell(val):
    """
    Разбирает значение ячейки:
    - 'в ноль' -> 0.0
    - 'стоп'/'stop'/'end' -> 'STOP'
    - числовая строка с разделителями -> float
    - NaN/None -> None
    """
    if pd.isna(val):
        return None
    s = str(val).strip()
    sl = s.lower()
    if sl in {'стоп', 'stop', 'end'}:
        return 'STOP'
    if sl == 'в ноль':
        return 0.0
    # Убираем неразрывные пробелы, артефакты, заменяем запятую на точку
    s_clean = re.sub(r'[\s\xa0\u00a0Â]', '', s).replace(',', '.')
    try:
        return float(s_clean)
    except ValueError:
        return None

# Предпарсинг финансовых данных: добавляем столбцы _p_<месяц>
FIN_COLS = [c for c in fin_df.columns if c in ALL_MONTHS]
print(f"Финансовые столбцы найдены: {FIN_COLS}")

for col in FIN_COLS:
    fin_df[f'_p_{col}'] = fin_df[col].apply(parse_cell)

# =============================================================================
# 4. КЭШ ОТГРУЗОК: {project_id: {month: float|'STOP'|None}}
# =============================================================================
# Суммируем по всем строкам с одинаковым id
print("Строю кэш отгрузок...")
shipment_cache = {}

for pid, grp in fin_df.groupby('id'):
    cache = {}
    for col in ALL_MONTHS:
        pcol = f'_p_{col}'
        if pcol not in fin_df.columns:
            cache[col] = None
            continue
        vals = grp[pcol].tolist()
        if any(v == 'STOP' for v in vals):
            cache[col] = 'STOP'
        else:
            non_none = [v for v in vals if v is not None]
            cache[col] = sum(non_none) if non_none else None
    shipment_cache[pid] = cache

print(f"Кэш построен для {len(shipment_cache)} проектов")

# =============================================================================
# 5. ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# =============================================================================
def prev_month(month_name):
    """Возвращает предыдущий месяц или None"""
    idx = MONTH_IDX.get(month_name)
    if idx is None or idx == 0:
        return None
    return ALL_MONTHS[idx - 1]

def is_excluded(pid, last_month):
    """
    Исключаем проект если STOP встречается в last_month или раньше
    (т.е. проект прекратил работу до или в последний месяц действия контракта)
    """
    last_idx = MONTH_IDX.get(last_month, -1)
    ships = shipment_cache.get(pid, {})
    for i in range(last_idx + 1):
        if ships.get(ALL_MONTHS[i]) == 'STOP':
            return True
    return False

def get_base_shipment(pid, last_month):
    """
    Базовая отгрузка за последний месяц контракта (для знаменателя).
    Если значение = 0 ('в ноль'), берём предыдущий месяц.
    Возвращает float или None (если исключить).
    """
    if is_excluded(pid, last_month):
        return None
    ships = shipment_cache.get(pid, {})
    val = ships.get(last_month)
    if val is None or val == 'STOP':
        return None
    if val == 0:
        prev = prev_month(last_month)
        if prev:
            pv = ships.get(prev)
            if pv is not None and pv != 'STOP' and pv > 0:
                return pv
        return None
    return val

def get_prolongation_shipment(pid, prol_month):
    """
    Отгрузка проекта в месяц пролонгации (для числителя).
    Возвращает float или None.
    """
    ships = shipment_cache.get(pid, {})
    val = ships.get(prol_month)
    if val is None or val == 'STOP':
        return None
    return val  # может быть 0 — это нормально для числителя

# =============================================================================
# 6. РАСЧЁТ КОЭФФИЦИЕНТОВ
# =============================================================================
def calc_month_coefficients(subset_prol_df):
    """
    Рассчитывает K1 и K2 для каждого месяца 2023.
    subset_prol_df — строки пролонгаций (весь отдел или один АМ).

    Для месяца M (месяц расчёта = месяц пролонгации):

    K1 рассчитывается для проектов, у которых:
      - Срок действия истёк в месяце M-1 (т.е. month_norm == M-1)
      - Проект НЕ исключён (нет STOP в M-1 или раньше)
      Знаменатель K1: сумма базовых отгрузок за M-1
      Числитель K1: сумма отгрузок в M тех проектов, которые ПРОДОЛЖИЛИ работу в M

    K2 рассчитывается для проектов, у которых:
      - Срок действия истёк в месяце M-2 (т.е. month_norm == M-2)
      - Проект НЕ пролонгирован в M-1 (нет отгрузки > 0 в M-1)
      - Проект НЕ исключён
      Знаменатель K2: сумма базовых отгрузок за M-2 (для не пролонгированных в M-1)
      Числитель K2: сумма отгрузок в M тех проектов, которые начали работу в M
    """
    rows = []

    for calc_month in MONTHS_2023:
        m1 = prev_month(calc_month)   # M-1
        m2 = prev_month(m1) if m1 else None  # M-2

        # ---- K1 ----
        k1_num = 0.0
        k1_den = 0.0
        k1_prol_count = 0
        k1_total_count = 0

        if m1 and m1 in MONTH_IDX:
            # Проекты, у которых контракт истёк в M-1
            expired_m1 = subset_prol_df[subset_prol_df['month_norm'] == m1]

            for _, row in expired_m1.iterrows():
                pid = row['id']
                base = get_base_shipment(pid, m1)
                if base is None:
                    continue  # исключаем проект
                k1_den += base
                k1_total_count += 1

                # Проверяем, была ли отгрузка в месяц пролонгации (calc_month)
                prol_ship = get_prolongation_shipment(pid, calc_month)
                if prol_ship is not None and prol_ship > 0:
                    k1_num += prol_ship
                    k1_prol_count += 1

        k1 = k1_num / k1_den if k1_den > 0 else None

        # ---- K2 ----
        k2_num = 0.0
        k2_den = 0.0
        k2_prol_count = 0
        k2_total_count = 0

        if m2 and m2 in MONTH_IDX and m1 and m1 in MONTH_IDX:
            # Проекты, у которых контракт истёк в M-2
            expired_m2 = subset_prol_df[subset_prol_df['month_norm'] == m2]

            for _, row in expired_m2.iterrows():
                pid = row['id']
                base = get_base_shipment(pid, m2)
                if base is None:
                    continue  # исключаем проект

                # Проверяем, НЕ пролонгирован ли в M-1
                ship_m1 = get_prolongation_shipment(pid, m1)
                if ship_m1 is not None and ship_m1 > 0:
                    continue  # уже пролонгировался в M-1, не считаем в K2

                k2_den += base
                k2_total_count += 1

                # Проверяем, была ли отгрузка в calc_month
                prol_ship = get_prolongation_shipment(pid, calc_month)
                if prol_ship is not None and prol_ship > 0:
                    k2_num += prol_ship
                    k2_prol_count += 1

        k2 = k2_num / k2_den if k2_den > 0 else None

        rows.append({
            'month': calc_month,
            'k1_num': k1_num,
            'k1_den': k1_den,
            'k1': k1,
            'k1_prolonged': k1_prol_count,
            'k1_total': k1_total_count,
            'k2_num': k2_num,
            'k2_den': k2_den,
            'k2': k2,
            'k2_prolonged': k2_prol_count,
            'k2_total': k2_total_count,
        })

    return pd.DataFrame(rows)

def calc_annual(monthly_df):
    """Годовые коэффициенты = сумма числителей / сумма знаменателей"""
    k1_num = monthly_df['k1_num'].sum()
    k1_den = monthly_df['k1_den'].sum()
    k2_num = monthly_df['k2_num'].sum()
    k2_den = monthly_df['k2_den'].sum()
    return {
        'k1_annual': k1_num / k1_den if k1_den > 0 else None,
        'k2_annual': k2_num / k2_den if k2_den > 0 else None,
        'k1_num_annual': k1_num,
        'k1_den_annual': k1_den,
        'k2_num_annual': k2_num,
        'k2_den_annual': k2_den,
    }

# =============================================================================
# 7. РАСЧЁТ ДЛЯ ОТДЕЛА И КАЖДОГО МЕНЕДЖЕРА
# =============================================================================
print("\nРассчитываю коэффициенты...")

# Весь отдел
dept_monthly = calc_month_coefficients(prol_df)
dept_annual = calc_annual(dept_monthly)
k1a_str = f"{dept_annual['k1_annual']:.3f}" if dept_annual['k1_annual'] else 'N/A'
k2a_str = f"{dept_annual['k2_annual']:.3f}" if dept_annual['k2_annual'] else 'N/A'
print(f"Отдел: K1_год={k1a_str}, K2_год={k2a_str}")

# Каждый менеджер
am_list = sorted(prol_df['AM'].unique())
am_results = {}
for am in am_list:
    am_prol = prol_df[prol_df['AM'] == am]
    monthly = calc_month_coefficients(am_prol)
    annual = calc_annual(monthly)
    am_results[am] = {'monthly': monthly, 'annual': annual}
    k1a = f"{annual['k1_annual']:.3f}" if annual['k1_annual'] is not None else 'N/A'
    k2a = f"{annual['k2_annual']:.3f}" if annual['k2_annual'] is not None else 'N/A'
    print(f"  {am}: K1_год={k1a}, K2_год={k2a}")

# =============================================================================
# 8. СОЗДАНИЕ EXCEL ОТЧЁТА
# =============================================================================
print("\nСоздаю Excel отчёт...")

MONTH_SHORT = {
    'Январь 2023': 'Янв', 'Февраль 2023': 'Фев', 'Март 2023': 'Мар',
    'Апрель 2023': 'Апр', 'Май 2023': 'Май', 'Июнь 2023': 'Июн',
    'Июль 2023': 'Июл', 'Август 2023': 'Авг', 'Сентябрь 2023': 'Сен',
    'Октябрь 2023': 'Окт', 'Ноябрь 2023': 'Ноя', 'Декабрь 2023': 'Дек',
}

def fmt_pct(val):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return '-'
    return f"{val:.1%}"

def fmt_num(val):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return '-'
    return f"{val:,.0f}"

wb = Workbook()

# ---- Стили ----
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHEADER_FILL = PatternFill("solid", fgColor="2E75B6")
AM_FILL = PatternFill("solid", fgColor="D6E4F0")
DEPT_FILL = PatternFill("solid", fgColor="FFF2CC")
K1_FILL = PatternFill("solid", fgColor="E2EFDA")
K2_FILL = PatternFill("solid", fgColor="FCE4D6")
GOOD_FILL = PatternFill("solid", fgColor="C6EFCE")
BAD_FILL = PatternFill("solid", fgColor="FFC7CE")
BORDER = Border(
    left=Side(style='thin', color='BFBFBF'),
    right=Side(style='thin', color='BFBFBF'),
    top=Side(style='thin', color='BFBFBF'),
    bottom=Side(style='thin', color='BFBFBF'),
)

def hdr_font(bold=True, color='FFFFFF', size=11):
    return Font(bold=bold, color=color, size=size, name='Calibri')

def cell_font(bold=False, color='000000', size=10):
    return Font(bold=bold, color=color, size=size, name='Calibri')

def style_cell(cell, fill=None, font=None, align='center', border=True, num_format=None):
    if fill:
        cell.fill = fill
    if font:
        cell.font = font
    cell.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    if border:
        cell.border = BORDER
    if num_format:
        cell.number_format = num_format

# =============================================================================
# ЛИСТ 1: СВОДНАЯ ТАБЛИЦА (K1 и K2 по месяцам)
# =============================================================================
ws1 = wb.active
ws1.title = "Коэффициенты по месяцам"

months_short = [MONTH_SHORT[m] for m in MONTHS_2023]

# Заголовок
ws1.merge_cells('A1:B1')
ws1['A1'] = 'Коэффициенты пролонгации 2023'
ws1['A1'].font = Font(bold=True, size=14, color='1F4E79', name='Calibri')
ws1['A1'].alignment = Alignment(horizontal='left', vertical='center')

# Строка 2: подзаголовок
ws1['A2'] = 'Менеджер'
ws1['B2'] = 'Показатель'
style_cell(ws1['A2'], HEADER_FILL, hdr_font())
style_cell(ws1['B2'], HEADER_FILL, hdr_font())

col_offset = 3  # колонка C начинает месяцы
for i, ms in enumerate(months_short):
    c = ws1.cell(row=2, column=col_offset + i)
    c.value = ms
    style_cell(c, SUBHEADER_FILL, hdr_font())

# Итого за год
yr_col = col_offset + 12
ws1.cell(row=2, column=yr_col).value = '2023 Итого'
style_cell(ws1.cell(row=2, column=yr_col), HEADER_FILL, hdr_font())

ws1.row_dimensions[1].height = 25
ws1.row_dimensions[2].height = 30

# Данные по менеджерам и отделу
all_entities = [(am, am_results[am]) for am in am_list] + [('ОТДЕЛ ЦЕЛИКОМ', {'monthly': dept_monthly, 'annual': dept_annual})]

current_row = 3
for entity_name, data in all_entities:
    monthly_df = data['monthly']
    annual = data['annual']
    is_dept = entity_name == 'ОТДЕЛ ЦЕЛИКОМ'
    fill = DEPT_FILL if is_dept else AM_FILL

    # K1 строка
    r1 = current_row
    ws1.merge_cells(f'A{r1}:A{r1+1}')
    ws1[f'A{r1}'] = entity_name
    ws1[f'A{r1}'].font = Font(bold=is_dept, size=10, name='Calibri', color='1F4E79' if is_dept else '000000')
    ws1[f'A{r1}'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws1[f'A{r1}'].fill = fill
    ws1[f'A{r1}'].border = BORDER

    ws1[f'B{r1}'] = 'K1'
    style_cell(ws1[f'B{r1}'], K1_FILL, Font(bold=True, size=10, color='375623', name='Calibri'))

    # K2 строка
    r2 = current_row + 1
    ws1[f'B{r2}'] = 'K2'
    style_cell(ws1[f'B{r2}'], K2_FILL, Font(bold=True, size=10, color='843C0C', name='Calibri'))
    ws1[f'A{r2}'].fill = fill
    ws1[f'A{r2}'].border = BORDER

    for i, row_data in monthly_df.iterrows():
        col = col_offset + i

        k1_val = row_data['k1']
        k2_val = row_data['k2']

        c1 = ws1.cell(row=r1, column=col)
        c2 = ws1.cell(row=r2, column=col)

        c1.value = k1_val if k1_val is not None else None
        c2.value = k2_val if k2_val is not None else None

        for c, val in [(c1, k1_val), (c2, k2_val)]:
            if val is not None:
                c.number_format = '0.0%'
                if val >= 0.7:
                    c.fill = GOOD_FILL
                elif val < 0.4:
                    c.fill = BAD_FILL
                else:
                    c.fill = PatternFill("solid", fgColor="FFEB9C")
            else:
                c.value = '-'
            c.font = Font(size=10, name='Calibri', bold=is_dept)
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border = BORDER

    # Годовые итоги
    c1y = ws1.cell(row=r1, column=yr_col)
    c2y = ws1.cell(row=r2, column=yr_col)

    k1a = annual['k1_annual']
    k2a = annual['k2_annual']

    for c, val in [(c1y, k1a), (c2y, k2a)]:
        c.value = val if val is not None else None
        if val is not None:
            c.number_format = '0.0%'
            if val >= 0.7:
                c.fill = GOOD_FILL
            elif val < 0.4:
                c.fill = BAD_FILL
            else:
                c.fill = PatternFill("solid", fgColor="FFEB9C")
        else:
            c.value = '-'
        c.font = Font(size=10, bold=True, name='Calibri')
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = BORDER

    current_row += 2

# Ширина столбцов
ws1.column_dimensions['A'].width = 32
ws1.column_dimensions['B'].width = 6
for i in range(13):
    ws1.column_dimensions[get_column_letter(col_offset + i)].width = 8
ws1.column_dimensions[get_column_letter(yr_col)].width = 10

# Закрепляем строки заголовка
ws1.freeze_panes = 'C3'

# =============================================================================
# ЛИСТ 2: ДЕТАЛИЗАЦИЯ (числители, знаменатели, кол-ва)
# =============================================================================
ws2 = wb.create_sheet("Детализация")

headers2 = ['Менеджер', 'Месяц', 'K1', 'K1 числ. (отгр.)', 'K1 знам. (база)', 'K1 пролонг. (проектов)', 'K1 всего (проектов)',
            'K2', 'K2 числ. (отгр.)', 'K2 знам. (база)', 'K2 пролонг. (проектов)', 'K2 всего (проектов)']

for ci, h in enumerate(headers2, 1):
    c = ws2.cell(row=1, column=ci, value=h)
    style_cell(c, HEADER_FILL, hdr_font(), border=True)

ws2.row_dimensions[1].height = 35

detail_row = 2
for entity_name, data in all_entities:
    monthly_df = data['monthly']
    is_dept = entity_name == 'ОТДЕЛ ЦЕЛИКОМ'
    fill = DEPT_FILL if is_dept else None

    for _, row in monthly_df.iterrows():
        vals = [
            entity_name,
            row['month'],
            row['k1'],
            row['k1_num'],
            row['k1_den'],
            row['k1_prolonged'],
            row['k1_total'],
            row['k2'],
            row['k2_num'],
            row['k2_den'],
            row['k2_prolonged'],
            row['k2_total'],
        ]
        for ci, v in enumerate(vals, 1):
            c = ws2.cell(row=detail_row, column=ci, value=v)
            c.font = Font(size=9, bold=is_dept, name='Calibri')
            c.alignment = Alignment(horizontal='center' if ci > 2 else 'left', vertical='center')
            c.border = BORDER
            if fill:
                c.fill = fill
            # Форматирование K1, K2
            if ci in (3, 8) and v is not None:
                c.number_format = '0.0%'
            elif ci in (4, 5, 9, 10) and v is not None:
                c.number_format = '#,##0'
        detail_row += 1

# Ширина столбцов
col_widths2 = [32, 18, 8, 18, 18, 22, 20, 8, 18, 18, 22, 20]
for ci, w in enumerate(col_widths2, 1):
    ws2.column_dimensions[get_column_letter(ci)].width = w

ws2.freeze_panes = 'C2'
ws2.auto_filter.ref = f'A1:{get_column_letter(len(headers2))}1'

# =============================================================================
# ЛИСТ 3: ЛЕГЕНДА
# =============================================================================
ws3 = wb.create_sheet("Методология")

legend = [
    ("МЕТОДОЛОГИЯ РАСЧЁТА КОЭФФИЦИЕНТОВ ПРОЛОНГАЦИИ", None, True),
    ("", None, False),
    ("Источники данных:", None, True),
    ("  prolongations.csv", "Таблица истечений контрактов: id проекта, месяц истечения, ответственный АМ", False),
    ("  financial_data.csv", "Финансовые данные: ежемесячные отгрузки по проектам", False),
    ("", None, False),
    ("Определения:", None, True),
    ("K1 (коэффициент пролонгации 1-го месяца)", "Доля суммы отгрузок проектов, пролонгированных в ПЕРВЫЙ месяц после истечения контракта, к сумме отгрузок последнего месяца всех истёкших проектов", False),
    ("K2 (коэффициент пролонгации 2-го месяца)", "Доля суммы отгрузок проектов, пролонгированных во ВТОРОЙ месяц, к сумме отгрузок последнего месяца проектов, НЕ пролонгированных в первый месяц", False),
    ("", None, False),
    ("Алгоритм расчёта для месяца M:", None, True),
    ("K1:", "Знаменатель = сумма базовых отгрузок за M-1 для проектов с истечением в M-1\n  Числитель = сумма отгрузок в M для проектов, имеющих ненулевую отгрузку в M", False),
    ("K2:", "Знаменатель = сумма базовых отгрузок за M-2 для проектов с истечением в M-2, НЕ пролонгированных в M-1\n  Числитель = сумма отгрузок в M для не-пролонгированных в M-1 проектов, имеющих отгрузку в M", False),
    ("", None, False),
    ("Годовой коэффициент:", "= Сумма всех месячных числителей / Сумма всех месячных знаменателей", False),
    ("", None, False),
    ("Специальные значения:", None, True),
    ("  «в ноль»", "Отгрузка = 0. Для знаменателя: если отгрузка = 0, берётся значение предыдущего месяца", False),
    ("  «стоп» / «stop» / «end»", "Проект завершён досрочно. Если встречается в последнем месяце контракта или ранее — проект ИСКЛЮЧАЕТСЯ из расчётов", False),
    ("", None, False),
    ("Цветовая кодировка коэффициентов:", None, True),
    ("  Зелёный", "K ≥ 70% (хороший результат)", False),
    ("  Жёлтый", "40% ≤ K < 70% (средний результат)", False),
    ("  Красный", "K < 40% (требует внимания)", False),
]

for lr, (key, val, is_hdr) in enumerate(legend, 1):
    c_key = ws3.cell(row=lr, column=1, value=key)
    c_key.font = Font(bold=is_hdr, size=11 if is_hdr else 10, name='Calibri',
                      color='1F4E79' if is_hdr else '000000')
    c_key.alignment = Alignment(horizontal='left', vertical='top')

    if val:
        c_val = ws3.cell(row=lr, column=2, value=val)
        c_val.font = Font(size=10, name='Calibri')
        c_val.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        ws3.row_dimensions[lr].height = 30 if '\n' in val else 20
    else:
        ws3.row_dimensions[lr].height = 8 if not key else 20

ws3.column_dimensions['A'].width = 42
ws3.column_dimensions['B'].width = 75

# Заголовок листа
ws3.merge_cells('A1:B1')
ws3['A1'].fill = PatternFill("solid", fgColor="1F4E79")
ws3['A1'].font = Font(bold=True, size=14, color='FFFFFF', name='Calibri')
ws3['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws3.row_dimensions[1].height = 30

# =============================================================================
# СОХРАНЕНИЕ
# =============================================================================
output_path = r'C:\Users\arman\Downloads\prolongation_report.xlsx'
wb.save(output_path)
print(f"\nОтчёт сохранён: {output_path}")

# =============================================================================
# ВЫВОД СВОДКИ В КОНСОЛЬ
# =============================================================================
print("\n" + "="*70)
print("СВОДКА РЕЗУЛЬТАТОВ")
print("="*70)
print(f"\nОТДЕЛ В ЦЕЛОМ:")
print(f"  K1 годовой: {fmt_pct(dept_annual['k1_annual'])}  (числ={fmt_num(dept_annual['k1_num_annual'])}, знам={fmt_num(dept_annual['k1_den_annual'])})")
print(f"  K2 годовой: {fmt_pct(dept_annual['k2_annual'])}  (числ={fmt_num(dept_annual['k2_num_annual'])}, знам={fmt_num(dept_annual['k2_den_annual'])})")

print("\nПО МЕНЕДЖЕРАМ:")
for am in am_list:
    ann = am_results[am]['annual']
    print(f"  {am}:")
    print(f"    K1={fmt_pct(ann['k1_annual'])}, K2={fmt_pct(ann['k2_annual'])}")

print("\nДЕТАЛИ ПО МЕСЯЦАМ (ОТДЕЛ):")
print(f"{'Месяц':<18} {'K1':>8} {'K2':>8} {'K1 числ':>12} {'K1 знам':>12} {'K2 числ':>12} {'K2 знам':>12}")
print("-"*84)
for _, row in dept_monthly.iterrows():
    m_short = MONTH_SHORT.get(row['month'], row['month'])
    print(f"{m_short:<18} {fmt_pct(row['k1']):>8} {fmt_pct(row['k2']):>8} "
          f"{fmt_num(row['k1_num']):>12} {fmt_num(row['k1_den']):>12} "
          f"{fmt_num(row['k2_num']):>12} {fmt_num(row['k2_den']):>12}")
