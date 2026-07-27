# -*- coding: utf-8 -*-
"""
Конвертер табеля рабочего времени в единый формат.

Использование:
    python tabel_convert.py "путь\к\присланному.xlsx"
    python tabel_convert.py "путь\к\присланному.xlsx" -o "результат.xlsx"

Или просто перетащить файл мышкой на "Обработать табель.bat".

На выходе — книга Excel из трёх листов:
    Табель   — основная таблица, живые формулы, группировка по отделам
    Сводка   — компактно по каждому сотруднику (для расчёта и проверки)
    Проверки — всё, что выглядит как ошибка в присланном файле
"""

import sys
import os
import re
import argparse
from datetime import date

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.pagebreak import Break


# ---------------------------------------------------------------- настройки

MONTHS = {
    'январь': 1, 'января': 1, 'февраль': 2, 'февраля': 2,
    'март': 3, 'марта': 3, 'апрель': 4, 'апреля': 4,
    'май': 5, 'мая': 5, 'июнь': 6, 'июня': 6,
    'июль': 7, 'июля': 7, 'август': 8, 'августа': 8,
    'сентябрь': 9, 'сентября': 9, 'октябрь': 10, 'октября': 10,
    'ноябрь': 11, 'ноября': 11, 'декабрь': 12, 'декабря': 12,
}
MONTH_NAME = ['', 'ЯНВАРЬ', 'ФЕВРАЛЬ', 'МАРТ', 'АПРЕЛЬ', 'МАЙ', 'ИЮНЬ',
              'ИЮЛЬ', 'АВГУСТ', 'СЕНТЯБРЬ', 'ОКТЯБРЬ', 'НОЯБРЬ', 'ДЕКАБРЬ']
MONTH_GEN = ['', 'января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
             'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря']
WD = ['ПН', 'ВТ', 'СР', 'ЧТ', 'ПТ', 'СБ', 'ВС']
WD_SET = set(WD) | {'ПОН', 'СУБ', 'ВОС'}

# Праздничные дни РК. Проверяйте раз в год — даты Курбан айта плавающие,
# переносы выходных правительство объявляет отдельно.
HOLIDAYS = {
    2025: {(1, 1), (1, 2), (1, 7), (3, 8), (3, 21), (3, 22), (3, 23),
           (5, 1), (5, 7), (5, 9), (6, 6), (7, 6), (8, 30), (10, 25), (12, 16)},
    2026: {(1, 1), (1, 2), (1, 7), (3, 8), (3, 21), (3, 22), (3, 23),
           (5, 1), (5, 7), (5, 9), (5, 27), (7, 6), (8, 30), (10, 25), (12, 16)},
    2027: {(1, 1), (1, 2), (1, 7), (3, 8), (3, 21), (3, 22), (3, 23),
           (5, 1), (5, 7), (5, 9), (5, 16), (7, 6), (8, 30), (10, 25), (12, 16)},
}

HOURS_PER_DAY = 8

# Коды невыходов. Ключ — как хранится, значение — расшифровка и цвет.
CODES = {
    'В':  ('Выходной',                'D9D9D9'),
    'О':  ('Отпуск',                  'C6EFCE'),
    'Б':  ('Больничный',              'FCE4D6'),
    'Бс': ('Отпуск без содержания',   'FFF2CC'),
    'Н':  ('Неявка (прогул)',         'FFC7CE'),
    'Ув': ('Уволен',                  'BFBFBF'),
    'К':  ('Командировка',            'DDEBF7'),
}
# Что во что превращаем при чтении присланного файла.
CODE_ALIASES = {
    'В': 'В', 'B': 'В', 'ВЫХ': 'В', 'ВЫХОДНОЙ': 'В',
    'О': 'О', 'ОТП': 'О', 'ОТПУСК': 'О',
    'Б': 'Б', 'БОЛ': 'Б', 'БОЛЬНИЧНЫЙ': 'Б',
    'БС': 'Бс', 'Б/С': 'Бс', 'БЕЗ СОДЕРЖАНИЯ': 'Бс',
    'Н': 'Н', 'ПР': 'Н', 'ПРОГУЛ': 'Н',
    'УВ': 'Ув', 'УВОЛЕН': 'Ув',
    'К': 'К', 'КОМ': 'К', 'КОМАНДИРОВКА': 'К',
}
ABSENCE_CODES = ['О', 'Б', 'Бс', 'Н', 'К']

# Приведение должностей к единому виду: опечатки и разнобой из присланных файлов.
POSITION_FIXES = [
    (r'контак[- ]?центра?', 'контакт-центра'),
    (r'менедже[ор]\b', 'менеджер'),
    (r'\bркц\b', 'РКЦ'),
]
# Должность -> отдел.
DEPARTMENTS = [
    (r'контакт-центр|ркц',   'Контакт-центр'),
    (r'коммерц',             'Коммерция'),
    (r'сопровожд',           'Сопровождение'),
    (r'механик|слесар|техни', 'Техническая служба'),
    (r'бухгалт|финанс',      'Бухгалтерия'),
    (r'логист|склад',        'Логистика'),
]

# ---------------------------------------------------------------- оформление

C_HEAD = '1F3864'      # шапка
C_DEPT = 'D6DCE4'      # строка отдела
C_TOTAL = 'FFF2CC'     # итоги
C_WKND = 'EDEDED'      # колонка выходного дня
C_HOLI = 'FBE5D6'      # колонка праздника
C_BAD = 'FFC7CE'       # ошибка

THIN = Side(style='thin', color='A6A6A6')
MED = Side(style='medium', color='1F3864')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

F_BASE = Font(name='Calibri', size=10)
F_BOLD = Font(name='Calibri', size=10, bold=True)
F_HEAD = Font(name='Calibri', size=9, bold=True, color='FFFFFF')
F_TITLE = Font(name='Calibri', size=16, bold=True, color='1F3864')
F_SUB = Font(name='Calibri', size=10, color='595959')

A_C = Alignment(horizontal='center', vertical='center', wrap_text=True)
A_L = Alignment(horizontal='left', vertical='center')


# ---------------------------------------------------------------- разбор

class Employee:
    def __init__(self, num, tab_no, name, position):
        self.num = num
        self.tab_no = tab_no
        self.name = name
        self.position = position
        self.department = ''
        self.days = {}        # день -> число часов или код
        self.src_row = None


def norm_text(v):
    if v is None:
        return ''
    return re.sub(r'\s+', ' ', str(v)).strip()


def parse_day_cell(v):
    """Вернуть ('work', часы) | ('code', код) | ('empty', None) | ('bad', как есть)."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return ('empty', None)
    if isinstance(v, bool):
        return ('bad', v)
    if isinstance(v, (int, float)):
        if 0 < v <= 24:
            return ('work', float(v))
        if v == 0:
            return ('empty', None)
        return ('bad', v)
    s = norm_text(v)
    if re.fullmatch(r'\d+([.,]\d+)?', s):
        h = float(s.replace(',', '.'))
        return ('work', h) if 0 < h <= 24 else ('bad', s)
    key = s.upper().replace('Ё', 'Е')
    if key in CODE_ALIASES:
        return ('code', CODE_ALIASES[key])
    return ('bad', s)


def fix_position(p):
    p = norm_text(p)
    if not p:
        return ''
    low = p.lower()
    for pat, rep in POSITION_FIXES:
        low = re.sub(pat, rep, low)
    low = re.sub(r'\s+', ' ', low).strip()
    return low[0].upper() + low[1:]


def department_of(position):
    low = (position or '').lower()
    for pat, name in DEPARTMENTS:
        if re.search(pat, low):
            return name
    return 'Отдел не указан' if not low else position


def find_day_header(ws):
    """Найти строку и колонку, где начинается ряд номеров дней 1,2,3,4,5."""
    for row in range(1, min(ws.max_row, 40) + 1):
        for col in range(1, min(ws.max_column, 30) + 1):
            vals = []
            for k in range(5):
                v = ws.cell(row=row, column=col + k).value
                vals.append(v if isinstance(v, int) else None)
            if vals == [1, 2, 3, 4, 5]:
                n = 0
                while n < 31:
                    v = ws.cell(row=row, column=col + n).value
                    if not isinstance(v, int) or v != n + 1:
                        break
                    n += 1
                if n >= 28:
                    return row, col, n
    raise SystemExit('Не нашёл в файле строку с номерами дней месяца (1, 2, 3 ...). '
                     'Похоже, это не табель или структура сильно другая.')


def find_period(ws, limit_row):
    """Достать месяц и год из заголовка."""
    for row in range(1, limit_row + 1):
        for col in range(1, min(ws.max_column, 50) + 1):
            s = norm_text(ws.cell(row=row, column=col).value).lower()
            if not s:
                continue
            for name, m in MONTHS.items():
                if name in s:
                    y = re.search(r'(20\d{2})', s)
                    if y:
                        return m, int(y.group(1))
    return None, None


def find_meta_columns(ws, day_row, day_col):
    """Колонки №, табельный номер, ФИО, должность — слева от дней."""
    cols = {'num': None, 'tab': None, 'name': None, 'pos': None}
    for col in range(1, day_col):
        for row in range(max(1, day_row - 2), day_row + 3):
            s = norm_text(ws.cell(row=row, column=col).value).lower()
            if not s:
                continue
            if s.startswith('№') and cols['num'] is None:
                cols['num'] = col
            elif 'табельн' in s and cols['tab'] is None:
                cols['tab'] = col
            elif ('ф.и.о' in s or 'фио' in s or 'сотрудник' in s) and cols['name'] is None:
                cols['name'] = col
            elif 'должност' in s and cols['pos'] is None:
                cols['pos'] = col
    if cols['name'] is None:
        # запасной вариант: самая широкая текстовая колонка слева
        cols['name'] = max(1, day_col - 2)
    return cols


def find_title(ws, day_row):
    for row in range(1, day_row):
        s = norm_text(ws.cell(row=row, column=1).value)
        if 'табель' in s.lower():
            return re.sub(r'^\s*ТАБЕЛЬ\s+РАБОЧЕГО\s+ВРЕМЕНИ\s*', '', s, flags=re.I).strip()
    return ''


def read_source(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]

    day_row, day_col, ndays = find_day_header(ws)
    month, year = find_period(ws, day_row)
    if not month:
        raise SystemExit('Не нашёл в заголовке месяц и год (например "ИЮЛЬ 2026г."). '
                         'Допишите их в файл или укажите ключами --month и --year.')
    meta = find_meta_columns(ws, day_row, day_col)
    subtitle = find_title(ws, day_row)

    employees, problems = [], []
    row = day_row + 1
    blank_streak = 0
    n = 0
    while row <= ws.max_row and blank_streak < 8:
        first = ' '.join(norm_text(ws.cell(row=row, column=c).value)
                         for c in range(1, day_col)).lower()
        if 'итог' in first:
            break

        name = norm_text(ws.cell(row=row, column=meta['name']).value)
        raw_days = {}
        for d in range(1, ndays + 1):
            v = ws.cell(row=row, column=day_col + d - 1).value
            if v is not None and str(v).strip():
                raw_days[d] = v

        # строка-подзаголовок исходника (ПН, ВТ, СР ...) — это не сотрудник
        if raw_days and not name:
            wd_like = sum(1 for v in raw_days.values()
                          if norm_text(v).upper().replace('Ё', 'Е')[:3] in WD_SET)
            if wd_like >= len(raw_days) * 0.6:
                row += 1
                continue

        if not name:
            if raw_days:
                problems.append((1, 'Строка без ФИО', f'строка {row} исходника',
                                 'В строке есть отметки по дням, но не указано ФИО — сотрудник пропущен.'))
            blank_streak += 1
            row += 1
            continue

        blank_streak = 0
        n += 1
        pos = fix_position(ws.cell(row=row, column=meta['pos']).value) if meta['pos'] else ''
        tab = norm_text(ws.cell(row=row, column=meta['tab']).value) if meta['tab'] else ''

        e = Employee(n, tab, name, pos)
        e.src_row = row
        e.department = department_of(pos)
        for d, v in raw_days.items():
            kind, val = parse_day_cell(v)
            if kind == 'work':
                e.days[d] = val
            elif kind == 'code':
                e.days[d] = val
            elif kind == 'bad':
                problems.append((1, name, f'день {d}',
                                 f'Непонятная отметка «{val}» — не число часов и не код из легенды. '
                                 f'В новый табель не перенесена.'))
        employees.append(e)
        row += 1

    return {
        'employees': employees,
        'problems': problems,
        'month': month,
        'year': year,
        'ndays': ndays,
        'subtitle': subtitle,
        'source': os.path.basename(path),
    }


# ---------------------------------------------------------------- проверки

def compact_days(nums):
    """[1,2,3,5,29,30,31] -> '1–3, 5, 29–31' — иначе перечень занимает полстроки."""
    if not nums:
        return ''
    out, start, prev = [], nums[0], nums[0]
    for n in list(nums[1:]) + [None]:
        if n == prev + 1:
            prev = n
            continue
        out.append(str(start) if start == prev else
                   f'{start}, {prev}' if prev == start + 1 else f'{start}–{prev}')
        start = prev = n
    return ', '.join(out)


def day_kind(year, month, d):
    dt = date(year, month, d)
    if (month, d) in HOLIDAYS.get(year, set()):
        return 'holiday'
    return 'weekend' if dt.weekday() >= 5 else 'work'


def norm_hours(year, month, ndays):
    return sum(HOURS_PER_DAY for d in range(1, ndays + 1)
               if day_kind(year, month, d) == 'work')


def audit(data):
    """Найти всё, что похоже на ошибку. Возвращает список (важность, кто, где, что),
    где важность: 1 — высокая, 2 — средняя, 3 — низкая."""
    p = list(data['problems'])
    year, month, ndays = data['year'], data['month'], data['ndays']
    emps = data['employees']
    norm = norm_hours(year, month, ndays)
    seen = {}
    no_tab, no_pos = [], []
    holiday_work = {}

    for e in emps:
        filled = len(e.days)
        hours = sum(v for v in e.days.values() if isinstance(v, (int, float)))

        if filled == 0:
            p.append((1, e.name, 'весь месяц', 'Ни одной отметки за месяц.'))
        elif filled < ndays:
            miss = [d for d in range(1, ndays + 1) if d not in e.days]
            p.append((1, e.name, f'не заполнено {ndays - filled} дн.',
                      'Пустые дни: ' + compact_days(miss) +
                      '. Непонятно, работал человек, отдыхал или ещё не был принят.'))

        # длинная серия рабочих дней подряд
        streak = best = 0
        for d in range(1, ndays + 1):
            if isinstance(e.days.get(d), (int, float)):
                streak += 1
                best = max(best, streak)
            else:
                streak = 0
        if best >= 14:
            p.append((1, e.name, f'{best} дн. подряд',
                      'Работа без единого выходного подряд. Скорее всего, забыли проставить «В».'))

        if hours > norm * 1.25:
            p.append((1, e.name, f'{hours:g} ч при норме {norm}',
                      f'Переработка более 25% от нормы. Требует оформления сверхурочных.'))

        key = e.name.lower().replace('ё', 'е')
        if key in seen:
            p.append((1, e.name, 'дубль',
                      f'ФИО встречается дважды (строки {seen[key]} и {e.src_row} исходника).'))
        seen[key] = e.src_row

        if len(e.name.split()) < 2:
            p.append((2, e.name, 'ФИО',
                      'Указано только имя без фамилии — сотрудника нельзя однозначно опознать.'))
        for d, v in e.days.items():
            if isinstance(v, (int, float)) and day_kind(year, month, d) == 'holiday':
                holiday_work.setdefault(d, []).append(e.name)
        if not e.position:
            no_pos.append(e.name)
        if not e.tab_no:
            no_tab.append(e.name)

    # работа в праздник: если вышел почти весь отдел, это одно событие, а не N замечаний
    for d, names in sorted(holiday_work.items()):
        where = f'{d} {MONTH_GEN[month]}'
        if len(names) >= 3:
            p.append((2, f'{len(names)} чел.', where,
                      'Работали в праздничный день — оплата в двойном размере. '
                      'Кто: ' + ', '.join(names) + '.'))
        else:
            for nm in names:
                p.append((2, nm, where, 'Работа в праздничный день — оплата '
                                        'в двойном размере, проверьте оформление.'))

    # массовые однотипные замечания сворачиваем в одну строку
    for names, where, single, mass in (
        (no_pos, 'должность',
         'Должность не указана — сотрудник попал в раздел «Отдел не указан».',
         'Должность не указана — эти сотрудники попали в раздел «Отдел не указан».'),
        (no_tab, 'таб. номер',
         'Табельный номер не заполнен.',
         'Табельные номера не заполнены. Заведите их один раз — и сотрудников '
         'можно будет сверять между месяцами не по написанию имени.'),
    ):
        if not names:
            continue
        if len(names) >= max(3, len(emps) * 0.5):
            p.append((3, f'{len(names)} чел. из {len(emps)}', where,
                      mass + ' Кто: ' + ', '.join(names) + '.'))
        else:
            for n in names:
                p.append((3, n, where, single))

    p.sort(key=lambda x: (x[0], x[1]))
    return p


# ---------------------------------------------------------------- запись

def build(data, out_path):
    year, month, ndays = data['year'], data['month'], data['ndays']
    emps = data['employees']
    norm = norm_hours(year, month, ndays)

    # порядок отделов — как встретились в исходнике
    order, groups = [], {}
    for e in emps:
        groups.setdefault(e.department, []).append(e)
        if e.department not in order:
            order.append(e.department)
    if 'Отдел не указан' in order:      # неопознанные — в конец
        order.append(order.pop(order.index('Отдел не указан')))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Табель'

    C_NUM, C_TAB, C_NAME, C_POS = 1, 2, 3, 4
    D0 = 5                              # первая колонка дня
    T0 = D0 + ndays                     # первая колонка итогов
    tot_cols = ['Дней', 'Часов', 'Вых.', 'О', 'Б', 'Бс', 'Н', 'К', 'Норма, ч', 'Откл., ч', 'Не запол.']
    LAST = T0 + len(tot_cols) - 1

    # ---- шапка документа
    ws.cell(row=1, column=1, value='ТАБЕЛЬ УЧЁТА РАБОЧЕГО ВРЕМЕНИ').font = F_TITLE
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=LAST - 8)
    ws.cell(row=1, column=1).alignment = A_L

    sub = f'{MONTH_NAME[month]} {year}'
    if data['subtitle']:
        sub += f' · {data["subtitle"]}'
    ws.cell(row=2, column=1, value=sub).font = Font(name='Calibri', size=12, bold=True)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=LAST - 8)
    ws.cell(row=2, column=1).alignment = A_L

    ws.cell(row=3, column=1, value=f'Норма месяца при графике 5/2 — {norm // HOURS_PER_DAY} дн. / {norm} ч.'
                                   f'   Сотрудников — {len(emps)}.   Источник: {data["source"]}').font = F_SUB
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=LAST - 8)
    ws.cell(row=3, column=1).alignment = A_L

    ws.cell(row=1, column=LAST - 6, value='«УТВЕРЖДАЮ»').font = F_BOLD
    ws.cell(row=2, column=LAST - 6, value='_______________________ / ______________').font = F_BASE
    ws.cell(row=3, column=LAST - 6, value=f'«____» ________________ {year} г.').font = F_BASE
    for r in (1, 2, 3):
        ws.merge_cells(start_row=r, start_column=LAST - 6, end_row=r, end_column=LAST)
        ws.cell(row=r, column=LAST - 6).alignment = A_L

    # ---- шапка таблицы: строка 5 — числа, строка 6 — дни недели
    HR1, HR2 = 5, 6
    for col, title in ((C_NUM, '№'), (C_TAB, 'Таб. №'), (C_NAME, 'Ф.И.О.'), (C_POS, 'Должность')):
        ws.merge_cells(start_row=HR1, start_column=col, end_row=HR2, end_column=col)
        c = ws.cell(row=HR1, column=col, value=title)
        c.font, c.fill, c.alignment, c.border = F_HEAD, PatternFill('solid', fgColor=C_HEAD), A_C, BOX

    for d in range(1, ndays + 1):
        col = D0 + d - 1
        kind = day_kind(year, month, d)
        c1 = ws.cell(row=HR1, column=col, value=d)
        c2 = ws.cell(row=HR2, column=col, value=WD[date(year, month, d).weekday()])
        fill = PatternFill('solid', fgColor='C55A11' if kind == 'holiday'
                           else '2E5C8A' if kind == 'weekend' else C_HEAD)
        for c in (c1, c2):
            c.font, c.fill, c.alignment, c.border = F_HEAD, fill, A_C, BOX

    for i, t in enumerate(tot_cols):
        col = T0 + i
        ws.merge_cells(start_row=HR1, start_column=col, end_row=HR2, end_column=col)
        c = ws.cell(row=HR1, column=col, value=t)
        c.font, c.fill, c.alignment, c.border = F_HEAD, PatternFill('solid', fgColor='2F5597'), A_C, BOX

    # ---- строки сотрудников
    row = HR2 + 1
    n = 0
    dept_rows, emp_rows = [], []
    for dept in order:
        ws.cell(row=row, column=1, value=dept.upper())
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=LAST)
        c = ws.cell(row=row, column=1)
        c.font = Font(name='Calibri', size=10, bold=True, color='1F3864')
        c.fill = PatternFill('solid', fgColor=C_DEPT)
        c.alignment = Alignment(horizontal='left', vertical='center', indent=1)
        for col in range(1, LAST + 1):
            ws.cell(row=row, column=col).border = BOX
        dept_rows.append(row)
        first_emp = row + 1
        row += 1

        for e in sorted(groups[dept], key=lambda x: x.name.lower()):
            n += 1
            ws.cell(row=row, column=C_NUM, value=n)
            ws.cell(row=row, column=C_TAB, value=e.tab_no or None)
            ws.cell(row=row, column=C_NAME, value=e.name)
            ws.cell(row=row, column=C_POS, value=e.position or None)
            for d in range(1, ndays + 1):
                v = e.days.get(d)
                ws.cell(row=row, column=D0 + d - 1, value=v if v is not None else None)

            a, b = get_column_letter(D0), get_column_letter(D0 + ndays - 1)
            rng = f'{a}{row}:{b}{row}'
            f = [f'=COUNT({rng})', f'=SUM({rng})', f'=COUNTIF({rng},"В")']
            f += [f'=COUNTIF({rng},"{code}")' for code in ABSENCE_CODES]
            f += [norm, f'=SUM({rng})-{get_column_letter(T0 + 8)}{row}', f'={ndays}-COUNTA({rng})']
            for i, formula in enumerate(f):
                ws.cell(row=row, column=T0 + i, value=formula)

            for col in range(1, LAST + 1):
                c = ws.cell(row=row, column=col)
                c.border = BOX
                c.font = F_BASE
                c.alignment = A_L if col in (C_NAME, C_POS) else A_C
            emp_rows.append(row)
            row += 1

        # подытог отдела
        if row > first_emp:
            ws.cell(row=row, column=C_NUM, value=f'Итого по отделу «{dept}» — {row - first_emp} чел.')
            ws.merge_cells(start_row=row, start_column=C_NUM, end_row=row, end_column=C_POS)
            ws.cell(row=row, column=C_NUM).alignment = Alignment(
                horizontal='right', vertical='center', indent=1)
            for i in range(len(tot_cols)):
                col = get_column_letter(T0 + i)
                ws.cell(row=row, column=T0 + i,
                        value=f'=SUM({col}{first_emp}:{col}{row - 1})')
            for col in range(1, LAST + 1):
                c = ws.cell(row=row, column=col)
                c.border = BOX
                c.font = F_BOLD
                c.fill = PatternFill('solid', fgColor='EAEFF7')
                if col > C_POS:
                    c.alignment = A_C
            row += 1

    # ---- общий итог
    total_row = row
    ws.cell(row=total_row, column=C_NUM, value=f'ИТОГО ПО ОРГАНИЗАЦИИ — {len(emps)} чел.')
    ws.merge_cells(start_row=total_row, start_column=C_NUM, end_row=total_row, end_column=C_POS)
    for i in range(len(tot_cols)):
        col = get_column_letter(T0 + i)
        parts = '+'.join(f'{col}{r}' for r in emp_rows) or '0'
        ws.cell(row=total_row, column=T0 + i, value=f'={parts}')
    for col in range(1, LAST + 1):
        c = ws.cell(row=total_row, column=col)
        c.border = Border(left=THIN, right=THIN, top=MED, bottom=MED)
        c.font = Font(name='Calibri', size=11, bold=True, color='1F3864')
        c.fill = PatternFill('solid', fgColor=C_TOTAL)
        if col > C_POS:
            c.alignment = A_C
    ws.cell(row=total_row, column=C_NUM).alignment = Alignment(
        horizontal='right', vertical='center', indent=1)

    # ---- условное форматирование по дням
    day_range = f'{get_column_letter(D0)}{HR2 + 1}:{get_column_letter(D0 + ndays - 1)}{total_row - 1}'
    for code, (_, color) in CODES.items():
        ws.conditional_formatting.add(day_range, CellIsRule(
            operator='equal', formula=[f'"{code}"'],
            fill=PatternFill('solid', fgColor=color)))
    ws.conditional_formatting.add(day_range, FormulaRule(
        formula=[f'AND({get_column_letter(D0)}{HR2 + 1}="",'
                 f'$A{HR2 + 1}<>"")'],
        fill=PatternFill('solid', fgColor='FFF7F7'), stopIfTrue=False))

    # отклонение от нормы
    dev = f'{get_column_letter(T0 + 9)}{HR2 + 1}:{get_column_letter(T0 + 9)}{total_row}'
    ws.conditional_formatting.add(dev, CellIsRule(
        operator='lessThan', formula=['0'], font=Font(color='9C0006', bold=True)))
    ws.conditional_formatting.add(dev, CellIsRule(
        operator='greaterThan', formula=['0'], font=Font(color='1F5C1F', bold=True)))
    # незаполненные дни
    nf = f'{get_column_letter(T0 + 10)}{HR2 + 1}:{get_column_letter(T0 + 10)}{total_row}'
    ws.conditional_formatting.add(nf, CellIsRule(
        operator='greaterThan', formula=['0'],
        fill=PatternFill('solid', fgColor=C_BAD), font=Font(color='9C0006', bold=True)))

    # ---- заливка колонок выходных на всём поле данных
    for d in range(1, ndays + 1):
        kind = day_kind(year, month, d)
        if kind == 'work':
            continue
        color = C_HOLI if kind == 'holiday' else C_WKND
        for r in range(HR2 + 1, total_row + 1):
            c = ws.cell(row=r, column=D0 + d - 1)
            if c.fill.fgColor.rgb in (None, '00000000'):
                c.fill = PatternFill('solid', fgColor=color)

    # ---- легенда
    lr = total_row + 2
    ws.cell(row=lr, column=1, value='Условные обозначения').font = F_BOLD
    for i, (code, (title, color)) in enumerate(CODES.items()):
        r = lr + 1 + i
        c = ws.cell(row=r, column=1, value=code)
        c.fill = PatternFill('solid', fgColor=color)
        c.alignment, c.border, c.font = A_C, BOX, F_BOLD
        ws.cell(row=r, column=2, value=title).font = F_BASE
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    r = lr + 1 + len(CODES)
    ws.cell(row=r, column=1, value='8').alignment = A_C
    ws.cell(row=r, column=1).border = BOX
    ws.cell(row=r, column=2, value='Число — отработанные часы за день').font = F_BASE
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    ws.cell(row=r + 1, column=1, value='Пустая ячейка — день не заполнен, требует уточнения').font = F_SUB
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=8)

    sr = r + 3
    ws.cell(row=sr, column=1, value='Табель составил: ______________________ / ____________________').font = F_BASE
    ws.merge_cells(start_row=sr, start_column=1, end_row=sr, end_column=10)
    ws.cell(row=sr + 2, column=1, value='Руководитель подразделения: ______________________ / ____________________').font = F_BASE
    ws.merge_cells(start_row=sr + 2, start_column=1, end_row=sr + 2, end_column=10)

    # ---- геометрия и печать
    ws.column_dimensions['A'].width = 4.5
    ws.column_dimensions['B'].width = 8
    ws.column_dimensions['C'].width = 26
    ws.column_dimensions['D'].width = 24
    for d in range(ndays):
        ws.column_dimensions[get_column_letter(D0 + d)].width = 3.6
    for i, t in enumerate(tot_cols):
        ws.column_dimensions[get_column_letter(T0 + i)].width = 9 if len(t) > 5 else 5.5
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[HR1].height = 18
    ws.row_dimensions[HR2].height = 16
    for r in dept_rows:
        ws.row_dimensions[r].height = 18

    ws.freeze_panes = f'{get_column_letter(D0)}{HR2 + 1}'
    ws.auto_filter.ref = f'A{HR1}:{get_column_letter(LAST)}{total_row - 1}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f'{HR1}:{HR2}'
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.4

    build_summary(wb, data, emps, order, groups, norm, T0, tot_cols, HR2)
    build_problems(wb, audit(data))
    wb.save(out_path)
    return out_path


def build_summary(wb, data, emps, order, groups, norm, T0, tot_cols, HR2):
    ws = wb.create_sheet('Сводка')
    year, month, ndays = data['year'], data['month'], data['ndays']

    ws.cell(row=1, column=1, value=f'СВОДКА ЗА {MONTH_NAME[month]} {year}').font = F_TITLE
    ws.cell(row=2, column=1, value='Считается из листа «Табель» — правьте табель, сводка обновится сама.').font = F_SUB

    heads = ['№', 'Ф.И.О.', 'Отдел', 'Должность', 'Отраб. дней', 'Отраб. часов',
             'Норма, ч', 'Откл., ч', 'Отпуск', 'Больн.', 'Б/с', 'Прогул', 'Команд.',
             'Выходных', 'Не заполнено']
    for i, h in enumerate(heads, start=1):
        c = ws.cell(row=4, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = F_HEAD, PatternFill('solid', fgColor=C_HEAD), A_C, BOX

    # соответствие: колонка сводки -> индекс в блоке итогов табеля
    src = {5: 0, 6: 1, 7: 8, 8: 9, 9: 3, 10: 4, 11: 5, 12: 6, 13: 7, 14: 2, 15: 10}

    row, n = 5, 0
    tab_row = HR2 + 1
    for dept in order:
        tab_row += 1                                  # строка заголовка отдела
        for e in sorted(groups[dept], key=lambda x: x.name.lower()):
            n += 1
            ws.cell(row=row, column=1, value=n)
            ws.cell(row=row, column=2, value=e.name)
            ws.cell(row=row, column=3, value=dept)
            ws.cell(row=row, column=4, value=e.position or '—')
            for col, idx in src.items():
                ws.cell(row=row, column=col,
                        value=f"='Табель'!{get_column_letter(T0 + idx)}{tab_row}")
            for col in range(1, len(heads) + 1):
                c = ws.cell(row=row, column=col)
                c.border, c.font = BOX, F_BASE
                c.alignment = A_L if col in (2, 3, 4) else A_C
            tab_row += 1
            row += 1
        tab_row += 1                                  # строка подытога отдела

    ws.cell(row=row, column=2, value='ИТОГО')
    for col in list(src) :
        L = get_column_letter(col)
        ws.cell(row=row, column=col, value=f'=SUM({L}5:{L}{row - 1})')
    for col in range(1, len(heads) + 1):
        c = ws.cell(row=row, column=col)
        c.border = Border(left=THIN, right=THIN, top=MED, bottom=MED)
        c.font = Font(name='Calibri', size=11, bold=True, color='1F3864')
        c.fill = PatternFill('solid', fgColor=C_TOTAL)
        c.alignment = A_L if col in (2, 3, 4) else A_C

    dev = f'H5:H{row}'
    ws.conditional_formatting.add(dev, CellIsRule(operator='lessThan', formula=['0'],
                                                  font=Font(color='9C0006', bold=True)))
    ws.conditional_formatting.add(dev, CellIsRule(operator='greaterThan', formula=['0'],
                                                  font=Font(color='1F5C1F', bold=True)))
    ws.conditional_formatting.add(f'O5:O{row}', CellIsRule(
        operator='greaterThan', formula=['0'],
        fill=PatternFill('solid', fgColor=C_BAD), font=Font(color='9C0006', bold=True)))

    for col, w in zip('ABCDEFGHIJKLMNO',
                      [4.5, 26, 20, 24, 11, 12, 9, 9, 8, 8, 7, 8, 9, 10, 13]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'E5'
    ws.auto_filter.ref = f'A4:O{row - 1}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


LEVELS = {1: ('Высокая', 'FFC7CE', '9C0006'),
          2: ('Средняя', 'FFEB9C', '9C6500'),
          3: ('Низкая',  'DDEBF7', '2F5597')}


def build_problems(wb, problems):
    ws = wb.create_sheet('Проверки')
    counts = {lvl: sum(1 for p in problems if p[0] == lvl) for lvl in LEVELS}

    ws.cell(row=1, column=1, value='ЧТО ПРОВЕРИТЬ В ИСХОДНОМ ФАЙЛЕ').font = F_TITLE
    ws.cell(row=2, column=1,
            value=f'Замечаний: {len(problems)} — высокой важности {counts[1]}, '
                  f'средней {counts[2]}, низкой {counts[3]}. Это не ошибки нового табеля: '
                  f'так пришло от составителя, и это стоит уточнить.').font = F_SUB

    for i, h in enumerate(['№', 'Важность', 'Сотрудник', 'Где', 'Что не так'], start=1):
        c = ws.cell(row=4, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = F_HEAD, PatternFill('solid', fgColor=C_HEAD), A_C, BOX

    row = 5
    for i, (lvl, who, where, what) in enumerate(problems, start=1):
        title, bg, fg = LEVELS[lvl]
        ws.cell(row=row, column=1, value=i)
        c = ws.cell(row=row, column=2, value=title)
        c.fill = PatternFill('solid', fgColor=bg)
        c.font = Font(name='Calibri', size=10, bold=True, color=fg)
        ws.cell(row=row, column=3, value=who)
        ws.cell(row=row, column=4, value=where)
        ws.cell(row=row, column=5, value=what)
        for col in range(1, 6):
            c = ws.cell(row=row, column=col)
            c.border = BOX
            if col != 2:
                c.font = F_BASE
            c.alignment = A_C if col in (1, 2, 4) else Alignment(
                horizontal='left', vertical='top', wrap_text=True)
        row += 1

    if not problems:
        ws.cell(row=5, column=3, value='Замечаний нет — файл пришёл корректным.').font = F_BASE

    for col, w in zip('ABCDE', [5, 11, 24, 22, 92]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A5'
    ws.auto_filter.ref = f'A4:E{max(row - 1, 5)}'
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ---------------------------------------------------------------- запуск

def default_out(src, data):
    folder = os.path.dirname(os.path.abspath(src))
    return os.path.join(folder, f'Табель {MONTH_NAME[data["month"]].capitalize()} '
                                f'{data["year"]} — единый формат.xlsx')


def convert(src, out=None):
    """Обработать один файл. Возвращает разбор исходника со сводными числами.
    Если прошлый результат открыт в Excel, сохраняем рядом под номером, а не падаем."""
    data = read_source(src)
    out = out or default_out(src, data)
    base, ext = os.path.splitext(out)

    for attempt in range(1, 21):
        target = out if attempt == 1 else f'{base} ({attempt}){ext}'
        try:
            build(data, target)
            emps = data['employees']
            norm = norm_hours(data['year'], data['month'], data['ndays'])
            hours = sum(v for e in emps for v in e.days.values()
                        if isinstance(v, (int, float)))
            days = sum(1 for e in emps for v in e.days.values()
                       if isinstance(v, (int, float)))
            return {
                'out': target,
                'source': src,
                'data': data,
                'problems': audit(data),
                'employees': len(emps),
                'hours': hours,
                'days': days,
                'norm_total': norm * len(emps),
                'month': data['month'],
                'year': data['year'],
            }
        except PermissionError:
            continue

    raise SystemExit(f'Не удалось сохранить результат в папку:\n{os.path.dirname(out)}\n\n'
                     f'Закройте открытые в Excel табели и попробуйте ещё раз.')


def run_gui(src=None):
    """Открыть окно приложения (tabel_app.py)."""
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import tabel_app
    tabel_app.run(src)


def main():
    # Запуск без консоли (ярлык, pythonw) — открываем окно, а не печатаем в никуда.
    if sys.stdout is None:
        run_gui(sys.argv[1] if len(sys.argv) > 1 else None)
        return
    if len(sys.argv) == 1:
        run_gui()
        return

    ap = argparse.ArgumentParser(description='Привести присланный табель к единому формату.')
    ap.add_argument('src', help='присланный файл .xlsx')
    ap.add_argument('-o', '--out', help='куда сохранить (по умолчанию рядом с исходником)')
    args = ap.parse_args()

    if not os.path.isfile(args.src):
        raise SystemExit(f'Файл не найден: {args.src}')

    res = convert(args.src, args.out)
    print(f'Готово: {res["out"]}')
    print(f'Сотрудников: {res["employees"]}   '
          f'Замечаний к исходнику: {len(res["problems"])}')
    return res['out']


if __name__ == '__main__':
    main()
