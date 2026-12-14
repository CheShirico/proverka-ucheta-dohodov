"""Проверка книги учёта доходов и расходов. Файл только читается.

Запуск:  python -I audit.py "книга.xlsx"            список находок по пунктам чек-листа
         python -I audit.py "книга.xlsx" --dump ЛИСТ [A1:L40]  ячейки листа или диапазона
"""
import argparse
import calendar
import collections
import datetime as dt
import io
import posixpath
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.formula.translate import TranslatorError, Translator
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import range_boundaries

MONTHS = ['январь', 'февраль', 'март', 'апрель', 'май', 'июнь', 'июль',
          'август', 'сентябрь', 'октябрь', 'ноябрь', 'декабрь']
WEEKDAYS = ['понедельник', 'вторник', 'среда', 'четверг', 'пятница', 'суббота', 'воскресенье']
TOL = 0.01

found = collections.defaultdict(list)


def add(group, sheet, cell, text):
    found[group].append(f'{sheet}!{cell}: {text}' if cell else f'{sheet}: {text}')


def num(x):
    return x if isinstance(x, (int, float)) and not isinstance(x, bool) else 0


def is_num(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def norm(x):
    return str(x or '').strip().lower()


def money(x):
    return f'{x:,.2f}'.replace(',', ' ')


def is_formula(x):
    return isinstance(x, str) and x.startswith('=')


def month_layout(ws, wv):
    """Блок дней (A=дата, B=доход) и блок расходов ниже второго заголовка «Дата»."""
    if norm(wv['A1'].value) != 'дата':
        return None
    days, r = [], 2
    while isinstance(wv.cell(r, 1).value, dt.datetime):
        days.append(r)
        r += 1
    if not days:
        return None
    exp = []
    for h in range(r, r + 20):
        if norm(wv.cell(h, 1).value) == 'дата':
            e = h + 1
            while isinstance(wv.cell(e, 1).value, dt.datetime):
                exp.append(e)
                e += 1
            break
    return {'days': days, 'total': days[-1] + 1, 'exp': exp,
            'exp_total': exp[-1] + 1 if exp else None}


def check_calendar(name, wv, lay):
    dates = [wv.cell(r, 1).value for r in lay['days']]
    first = dates[0]
    need = calendar.monthrange(first.year, first.month)[1]
    if first.day != 1 or len(dates) != need:
        add(2, name, 'A', f'в блоке дней {len(dates)} строк с {first:%d.%m.%Y}, в месяце {need} дней')
    for r, a, b in zip(lay['days'][1:], dates, dates[1:]):
        if (b - a).days != 1:
            add(2, name, f'A{r}', f'разрыв или повтор даты: {a:%d.%m} -> {b:%d.%m}')
    if norm(name) in MONTHS and MONTHS.index(norm(name)) + 1 != first.month:
        add(2, name, 'A2', f'название листа не совпадает с месяцем даты {first:%d.%m.%Y}')
    for r, d in zip(lay['days'], dates):
        written, real = wv.cell(r, 3).value, WEEKDAYS[d.weekday()]
        if written is not None and norm(written) != real:
            add(2, name, f'C{r}', f'{d:%d.%m.%Y} написано «{written}», по календарю «{real}»')
    for r, d in zip(lay['exp'], dates):
        if wv.cell(r, 1).value != d:
            add(2, name, f'A{r}', 'дата в блоке расходов не совпадает с датой в блоке дней')


def check_totals(name, ws, wv, lay):
    def column_total(rows, total_row, col):
        L = get_column_letter(col)
        shown = wv.cell(total_row, col).value
        if not is_formula(ws.cell(total_row, col).value) and not is_num(shown):
            return
        calc = sum(num(wv.cell(r, col).value) for r in rows)
        formula = str(ws.cell(total_row, col).value)
        typed = not formula.startswith('=')
        if (typed or formula.upper().startswith('=SUM(')) and abs(num(shown) - calc) > TOL:
            add(1, name, f'{L}{total_row}', f'итог {money(num(shown))}, пересчёт {money(calc)} ({formula})')

    for col in (2, 4, 5, 6):
        column_total(lay['days'], lay['total'], col)
    for r in lay['days']:
        parts = num(wv.cell(r, 4).value) + num(wv.cell(r, 5).value)
        if abs(num(wv.cell(r, 2).value) - parts) > TOL:
            add(1, name, f'B{r}', f'доход дня {money(num(wv.cell(r, 2).value))}, а D+E = {money(parts)}')
    if lay['exp']:
        for col in range(2, 11):
            column_total(lay['exp'], lay['exp_total'], col)


def check_pattern_outliers(name, ws, rows, cols, label):
    """Формула, отличающаяся от большинства формул в том же столбце."""
    for col in cols:
        L = get_column_letter(col)
        shapes = collections.defaultdict(list)
        for r in rows:
            f = ws.cell(r, col).value
            # формулы без ссылок на ячейки — это ручной ввод вида =100+200
            if is_formula(f) and re.search(r'[A-Z]+\$?\d', f):
                shapes[Translator(f, origin=f'{L}{r}').translate_formula(f'{L}500')].append((r, f))
        if len(shapes) < 2:
            continue
        main = max(shapes.values(), key=len)
        if len(main) < 5:
            continue
        for cells in shapes.values():
            if cells is not main and len(cells) <= 3:
                for r, f in cells:
                    add(1, name, f'{L}{r}', f'формула {f} не похожа на соседние ({label})')


def check_weekday_summary(name, ws, wv, lay):
    truth = collections.Counter()
    for r in lay['days']:
        truth[WEEKDAYS[wv.cell(r, 1).value.weekday()]] += num(wv.cell(r, 2).value)
    seen, short = {}, []
    for r in range(2, 12):
        for c in range(7, 14):
            key = norm(wv.cell(r, c).value)
            nxt = ws.cell(r, c + 1).value
            if key in WEEKDAYS and is_formula(nxt) and 'SUMIF' in nxt.upper():
                cell = f'{get_column_letter(c + 1)}{r}'
                shown = num(wv.cell(r, c + 1).value)
                seen[key] = shown
                if abs(shown - truth[key]) > TOL:
                    add(1, name, cell, f'«{key}» {money(shown)}, по датам {money(truth[key])} ({nxt})')
                ends = [int(x) for x in re.findall(r':\$?[A-Z]+\$?(\d+)', nxt)]
                if ends and min(ends) < lay['days'][-1]:
                    short.append((cell, min(ends)))
    if short:
        add(1, name, ', '.join(c for c, _ in short),
            f'диапазон кончается на строке {min(e for _, e in short)}, последний день в строке {lay["days"][-1]}')
    if len(seen) == 7:
        diff = sum(truth.values()) - sum(seen.values())
        if abs(diff) > TOL:
            add(1, name, '', f'сумма по дням недели меньше или больше дохода месяца на {money(diff)}')


def check_divisors(name, ws, lay):
    n = len(lay['days'])
    for row in ws.iter_rows():
        for c in row:
            m = re.fullmatch(r'=\$?([A-Z]+)\$?\d+/(\d+)', str(c.value))
            if m and 20 <= int(m.group(2)) <= 31 and int(m.group(2)) != n:
                add(1, name, c.coordinate, f'{c.value}: делитель {m.group(2)}, дней в месяце {n} (проверить смысл)')


def check_ranges(name, ws):
    """Соседнее число вне диапазона SUM/AVERAGE и разные диапазоны в одной строке итогов."""
    by_row = collections.defaultdict(list)
    for row in ws.iter_rows():
        for c in row:
            m = re.fullmatch(r'=(SUM|AVERAGE)\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)', str(c.value))
            if not m or m.group(2) != m.group(4):
                continue
            func, L, a, b = m.group(1), m.group(2), int(m.group(3)), int(m.group(5))
            if L == c.column_letter:
                by_row[(c.row, func)].append(((a, b), c.coordinate))
            for edge in (a - 1, b + 1):
                if edge < 1 or (L == c.column_letter and edge == c.row):
                    continue
                v = ws[f'{L}{edge}'].value
                if is_num(v) and v != 0:
                    add(1, name, c.coordinate, f'{c.value} не включает соседнее число {L}{edge} = {v}')
    for (r, func), items in by_row.items():
        spans = collections.Counter(s for s, _ in items)
        if len(spans) > 1:
            text = '; '.join(f'строки {a}-{b}: ' + ', '.join(x for s, x in items if s == (a, b))
                             for a, b in spans)
            add(1, name, f'строка {r}', f'{func} в одной строке берёт разные диапазоны ({text})')


def bank_layout(wv):
    for r in range(1, wv.max_row + 1):
        if norm(wv.cell(r, 1).value) == 'остаток на начало месяца':
            cols = {}
            for c in range(3, wv.max_column + 1):
                h = norm(wv.cell(r - 1, c).value)
                if h and h not in cols:
                    cols[h] = c
            end = next((e for e in range(r + 1, r + 8)
                        if norm(wv.cell(e, 1).value) == 'остаток на конец месяца'), None)
            if end:
                return {'start': r, 'end': end, 'fact': end + 1, 'cols': cols}
    return None


def check_bank(months, wbf, wbv):
    """months: список (лист, блок банка) по возрастанию даты."""
    for (prev, p), (cur, b) in zip(months, months[1:]):
        for head, c in b['cols'].items():
            if head in ('итого',) or head not in p['cols']:
                continue
            start = wbv[cur].cell(b['start'], c).value
            fact = wbv[prev].cell(p['fact'], p['cols'][head]).value
            formula = wbf[cur].cell(b['start'], c).value
            cell = f'{get_column_letter(c)}{b["start"]}'
            if is_num(start) and is_num(fact) and abs(start - fact) > TOL:
                add(1, cur, cell, f'«{head}»: начало {money(start)}, фактический конец листа {prev} '
                                  f'{money(fact)} ({formula})')
    for name, b in months:
        ws, wv = wbf[name], wbv[name]
        total_col = b['cols'].get('итого')
        for head, c in b['cols'].items():
            if head == 'итого':
                continue
            L = get_column_letter(c)
            end_value = ws.cell(b['end'], c).value
            flow = (num(wv.cell(b['start'], c).value) + num(wv.cell(b['start'] + 1, c).value)
                    - num(wv.cell(b['start'] + 2, c).value))
            if is_num(end_value) and abs(end_value - flow) > TOL:
                add(1, name, f'{L}{b["end"]}', f'«{head}»: расчётный остаток вписан числом {money(end_value)}, '
                                              f'начало + приход - расход = {money(flow)}')
            receipt = str(ws.cell(b['start'] + 1, c).value)
            if is_formula(receipt) and re.search(rf'(?<![A-Z!]){L}{b["fact"]}(?!\d)', receipt):
                add(1, name, f'{L}{b["start"] + 1}',
                    f'«{head}»: поступления выведены из фактического остатка ({receipt}), сверкой это не является')
            diff = str(ws.cell(b['fact'] + 1, c).value)
            if re.fullmatch(rf'={L}\d+\+{L}\d+', diff):
                add(1, name, f'{L}{b["fact"] + 1}', f'строка разницы складывает вместо вычитания ({diff})')
        copied = [f'{get_column_letter(c)}{b["fact"]}' for head, c in b['cols'].items()
                  if head != 'итого' and str(ws.cell(b['fact'], c).value).replace('$', '')
                  == f'={get_column_letter(c)}{b["end"]}']
        if copied:
            add(1, name, ', '.join(copied),
                'фактический остаток взят формулой из расчётного: сверкой это не является')
        if total_col:
            own = get_column_letter(total_col)
            formula = str(ws.cell(b['fact'], total_col).value)
            wrong = [m for m in re.findall(rf'(?<![A-Z!])([A-Z]+){b["end"]}(?!\d)', formula) if m != own]
            if wrong:
                add(1, name, f'{own}{b["fact"]}',
                    f'итог фактических остатков берёт расчётную строку {b["end"]}: '
                    f'{", ".join(x + str(b["end"]) for x in wrong)} ({formula})')
        for head, c in b['cols'].items():
            calc = wbv[name].cell(b['end'], c).value
            fact = wbv[name].cell(b['fact'], c).value
            if head != 'итого' and is_num(calc) and is_num(fact) and abs(calc - fact) > TOL:
                add(1, name, f'{get_column_letter(c)}{b["fact"]}',
                    f'«{head}»: расчётный остаток {money(calc)}, фактический {money(fact)}')
    for (prev, p), (cur, b) in zip(months, months[1:]):
        shared = [h for h in b['cols'] if h in p['cols'] and h != 'итого']
        a = [num(wbv[prev].cell(p['fact'], p['cols'][h]).value) for h in shared]
        z = [num(wbv[cur].cell(b['fact'], b['cols'][h]).value) for h in shared]
        if a == z and sum(1 for x in a if x) >= 3:
            add(1, cur, f'строка {b["fact"]}', f'фактические остатки полностью повторяют лист {prev}: возможно, копия')


def check_summary(name, ws, wv, sheet_by_month):
    """Лист сводки: строки по месяцам должны ссылаться на лист своего месяца."""
    rows = {}
    for r in range(1, ws.max_row + 1):
        for c in (1, 2):
            d = wv.cell(r, c).value
            if isinstance(d, dt.datetime) and d.day == 1 and r not in rows:
                rows[r] = d
        if r in rows and len(rows) >= 12:
            break
    for r, d in rows.items():
        refs = set()
        for c in range(1, ws.max_column + 1):
            for s in re.findall(r"'?([А-Яа-яЁё]+)'?!", str(ws.cell(r, c).value)):
                if norm(s) in MONTHS:
                    refs.add(s)
                    if MONTHS.index(norm(s)) + 1 != d.month:
                        add(1, name, f'{get_column_letter(c)}{r}', f'строка за {d:%m.%Y} ссылается на лист «{s}»')
        if not refs and d.month not in sheet_by_month:
            add(3, name, f'строка {r}', f'{MONTHS[d.month - 1]}: числа введены вручную, листа месяца нет в документе')
    sources = collections.defaultdict(lambda: collections.defaultdict(list))
    for r in rows:
        for c in range(1, ws.max_column + 1):
            m = re.fullmatch(r"='?[А-Яа-яЁё]+'?!\$?([A-Z]+)\$?\d+", str(ws.cell(r, c).value))
            if m:
                sources[c][m.group(1)].append(r)
    for c, by_letter in sources.items():
        if len(by_letter) > 1:
            text = '; '.join(f'столбец {k} в строках {", ".join(map(str, v))}' for k, v in by_letter.items())
            add(1, name, get_column_letter(c), f'один столбец сводки берёт разные столбцы листов месяцев ({text})')
    header = next((r for r in range(1, 10) if any(norm(x.value) == 'итого доход' for x in wv[r])), None)
    if not header:
        return
    heads = [norm(x.value) for x in wv[header]]
    first, total = (heads.index('доход') if 'доход' in heads else None), heads.index('итого доход')
    if first is None:
        return
    for r in rows:
        parts = sum(num(wv.cell(r, c + 1).value) for c in range(first, total))
        shown = num(wv.cell(r, total + 1).value)
        if abs(parts - shown) > TOL:
            add(1, name, f'{get_column_letter(total + 1)}{r}',
                f'ИТОГО ДОХОД {money(shown)}, сумма составляющих {money(parts)}')


def check_headers_and_errors(wbf, wbv):
    for ws in wbf.worksheets:
        wv = wbv[ws.title]
        errors = collections.defaultdict(list)
        for row in wv.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith('#'):
                    errors[c.value].append(c.coordinate)
        for kind, cells in errors.items():
            add(1, ws.title, ', '.join(cells), f'ошибка {kind}')
        for r in range(1, 3):
            row = [(c.coordinate, str(c.value).strip()) for c in wv[r]
                   if isinstance(c.value, str) and c.value.strip()]
            counts = collections.Counter(v for _, v in row)
            for v, k in counts.items():
                if k > 1:
                    add(3, ws.title, ', '.join(a for a, x in row if x == v), f'одинаковый заголовок «{v}»')


def check_charts(path, layouts):
    ns = {'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
          'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
    z = zipfile.ZipFile(path)
    charts = sorted(n for n in z.namelist() if re.fullmatch(r'xl/charts/chart\d+\.xml', n))
    for n in charts:
        root = ET.fromstring(z.read(n))
        for ref in root.iterfind('.//c:val//c:f', ns):
            m = re.fullmatch(r"'?(.+?)'?!\$B\$(\d+):\$B\$(\d+)", ref.text or '')
            if m and m.group(1) in layouts:
                last = layouts[m.group(1)]['days'][-1]
                if int(m.group(3)) < last:
                    add(1, m.group(1), posixpath.basename(n),
                        f'диаграмма по дням берёт {ref.text}, а дни идут до строки {last}')
        title = root.find('./c:chart/c:title', ns)
        if title is None or (title.find('.//a:t', ns) is None and title.find('.//c:strRef', ns) is None):
            add(3, posixpath.basename(n), '', 'у диаграммы нет своего текста названия (на экране возможен автозаголовок)')
    return len(charts)


def check_future(name, wv, lay, today):
    """Суммы, датированные позже дня проверки: это план или ошибка даты."""
    late = collections.Counter()
    for rows, cols in ((lay['days'], (2, 6)), (lay['exp'], range(2, 10))):
        for r in rows:
            d = wv.cell(r, 1).value
            value = sum(num(wv.cell(r, c).value) for c in cols)
            if d.date() > today and value:
                late[d.date()] += value
    if late:
        add(3, name, '', f'доходы и расходы с датами позже дня проверки {today:%d.%m.%Y}: '
                         f'{money(sum(late.values()))} (с {min(late):%d.%m} по {max(late):%d.%m})')


def check_repeated_entries(wbf, layouts):
    """Одинаковая некруглая ручная сумма в разных местах: кандидат в дубль."""
    places = collections.defaultdict(list)
    for name, lay in layouts.items():
        for r in lay['exp']:
            for c in range(2, 10):
                f = str(wbf[name].cell(r, c).value)
                if re.fullmatch(r'=\d+(\+\d+)+', f) and any(int(x) % 1000 for x in f[1:].split('+')):
                    places[f].append(f'{name}!{get_column_letter(c)}{r}')
    for f, cells in places.items():
        if len(cells) > 1:
            add(1, 'Расходы', '', f'возможный дубль {f}: {", ".join(cells)} (проверить по чекам)')


def some(items, limit=8):
    return ', '.join(items[:limit]) + (f' и ещё {len(items) - limit}' if len(items) > limit else '')


def check_hidden(wbf):
    """Скрытые листы, строки и столбцы с данными: они входят в итоги, но на экране их не видно."""
    for ws in wbf.worksheets:
        filled = [c for row in ws.iter_rows() for c in row if c.value not in (None, '')]
        if ws.sheet_state != 'visible':
            add(3, ws.title, '', f'лист скрыт, заполненных ячеек: {len(filled)}')
            continue
        used_rows = {c.row for c in filled}
        used_cols = {c.column for c in filled}
        rows = sorted(r for r, d in ws.row_dimensions.items() if (d.hidden or d.height == 0) and r in used_rows)
        cols = set()
        for letter, d in ws.column_dimensions.items():
            if d.hidden:  # одна запись может покрывать несколько столбцов подряд
                first = d.min or column_index_from_string(letter)
                cols.update(c for c in used_cols if first <= c <= (d.max or first))
        if rows:
            add(3, ws.title, '', f'скрытые строки с данными: {some([str(r) for r in rows])}')
        if cols:
            add(3, ws.title, '', f'скрытые столбцы с данными: {some([get_column_letter(c) for c in sorted(cols)])}')


def formula_tokens(formula):
    return [t for t in Tokenizer(formula).items if t.type != 'WHITE-SPACE']


def check_constants(wbf):
    """Числа, участвующие в арифметике формулы со ссылками (ставки, делители, поправки)."""
    places = collections.defaultdict(list)
    for ws in wbf.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if not is_formula(c.value):
                    continue
                tokens = formula_tokens(c.value)
                if not any(t.type == 'OPERAND' and t.subtype == 'RANGE' for t in tokens):
                    continue  # =100+200 это ручной ввод
                for i, t in enumerate(tokens):
                    if t.type != 'OPERAND' or t.subtype != 'NUMBER' or float(t.value) in (0, 1):
                        continue
                    around = tokens[max(i - 1, 0):i] + tokens[i + 1:i + 2]
                    if any(n.type == 'OPERATOR-INFIX' and n.value in '+-*/^' for n in around):
                        places[t.value].append(f'{ws.title}!{c.coordinate} {c.value}')
    for value, cells in places.items():
        add(3, 'Формулы', '', f'число {value} вписано внутрь формулы, ячеек {len(cells)}: {some(cells, 6)}')


def references(formula, sheet, wbf):
    for t in formula_tokens(formula):
        if t.type != 'OPERAND' or t.subtype != 'RANGE':
            continue
        target, _, area = t.value.rpartition('!')
        target = target.strip("'") or sheet
        if target not in wbf.sheetnames:
            continue
        try:
            c1, r1, c2, r2 = range_boundaries(area.replace('$', ''))
        except (ValueError, TypeError):
            continue  # именованный диапазон
        yield target, c1 or 1, r1 or 1, c2 or wbf[target].max_column, r2 or wbf[target].max_row


def check_circular(wbf):
    """Циклические ссылки: формула прямо или через другие ячейки зависит от самой себя."""
    cells = {(ws.title, c.row, c.column): c.value
             for ws in wbf.worksheets for row in ws.iter_rows() for c in row if is_formula(c.value)}
    by_sheet = collections.defaultdict(list)
    for key in cells:
        by_sheet[key[0]].append(key)
    graph = {}
    for key, formula in cells.items():
        graph[key] = [k for s, c1, r1, c2, r2 in references(formula, key[0], wbf)
                      for k in by_sheet[s] if r1 <= k[1] <= r2 and c1 <= k[2] <= c2]

    # алгоритм Тарьяна без рекурсии
    index, low, stack, on_stack = {}, {}, [], set()
    for root in graph:
        if root in index:
            continue
        work = [(root, iter(graph[root]))]
        index[root] = low[root] = len(index)
        stack.append(root)
        on_stack.add(root)
        while work:
            node, edges = work[-1]
            child = next(edges, None)
            if child is None:
                work.pop()
                if work:
                    parent = work[-1][0]
                    low[parent] = min(low[parent], low[node])
                if low[node] == index[node]:
                    loop = []
                    while True:
                        k = stack.pop()
                        on_stack.discard(k)
                        loop.append(k)
                        if k == node:
                            break
                    if len(loop) > 1 or node in graph[node]:
                        names = [f'{s}!{get_column_letter(c)}{r}' for s, r, c in sorted(loop)]
                        add(1, 'Формулы', '', f'циклическая ссылка: {some(names)}')
            elif child not in index:
                index[child] = low[child] = len(index)
                stack.append(child)
                on_stack.add(child)
                work.append((child, iter(graph[child])))
            elif child in on_stack:
                low[node] = min(low[node], index[child])


def check_typed_between_formulas(wbf):
    """Число там, где соседи с двух сторон считаются одной и той же формулой."""
    def shape(ws, r, c):
        if r < 1 or c < 1:
            return None
        cell = ws.cell(r, c)
        f = cell.value
        if not is_formula(f) or not re.search(r'[A-Z]+\$?\d', f):
            return None
        try:
            return Translator(f, origin=cell.coordinate).translate_formula('Z500')
        except TranslatorError:
            return None

    for ws in wbf.worksheets:
        numbers = [c for row in ws.iter_rows() for c in row if is_num(c.value)]
        for c in numbers:
            if any(line.startswith(f'{ws.title}!{c.coordinate}:') and 'вписан' in line for line in found[1]):
                continue
            for a, b, label in (((c.row - 1, c.column), (c.row + 1, c.column), 'в столбце'),
                                ((c.row, c.column - 1), (c.row, c.column + 1), 'в строке')):
                left, right = shape(ws, *a), shape(ws, *b)
                # соседи вида =C89 это копии одной ячейки: число между ними и есть настоящий ввод
                if left and left == right and not re.fullmatch(r'=\$?[A-Z]+\$?\d+', left):
                    add(1, ws.title, c.coordinate,
                        f'вписано число {c.value}, а соседние ячейки {label} считаются формулой '
                        f'({ws.cell(*a).value})')
                    break


def dump(wbf, wbv, sheet, area=None):
    for row in (wbf[sheet][area] if area else wbf[sheet].iter_rows()):
        out = []
        for c in row:
            if c.value is None:
                continue
            v = wbv[sheet][c.coordinate].value
            if isinstance(v, dt.datetime):
                v = v.strftime('%d.%m.%Y')
            out.append(f'{c.coordinate}={v!r} {{{c.value}}}' if is_formula(c.value) else f'{c.coordinate}:{v!r}')
        if out:
            print(' | '.join(out))


def main():
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    ap = argparse.ArgumentParser()
    ap.add_argument('path')
    ap.add_argument('--dump', nargs='+', metavar=('ЛИСТ', 'ДИАПАЗОН'))
    ap.add_argument('--today', type=dt.date.fromisoformat, default=dt.date.today(), help='ГГГГ-ММ-ДД')
    args = ap.parse_args()
    wbf = openpyxl.load_workbook(args.path)
    wbv = openpyxl.load_workbook(args.path, data_only=True)
    if args.dump:
        dump(wbf, wbv, *args.dump[:2])
        return

    log_sheet = 'Изменения'  # журнал исправлений, который создаёт apply_fixes.ps1
    for wb in (wbf, wbv):
        if log_sheet in wb.sheetnames:
            del wb[log_sheet]

    layouts, other = {}, []
    for ws in wbf.worksheets:
        lay = month_layout(ws, wbv[ws.title]) if norm(ws.title) in MONTHS else None
        if lay:
            layouts[ws.title] = lay
        else:
            other.append(ws.title)
    ordered = sorted(layouts, key=lambda s: wbv[s].cell(2, 1).value)

    for name in ordered:
        ws, wv, lay = wbf[name], wbv[name], layouts[name]
        check_calendar(name, wv, lay)
        check_totals(name, ws, wv, lay)
        check_pattern_outliers(name, ws, lay['days'], range(2, 7), 'блок дней')
        check_pattern_outliers(name, ws, lay['exp'], range(2, 13), 'блок расходов')
        check_weekday_summary(name, ws, wv, lay)
        check_divisors(name, ws, lay)
        check_future(name, wv, lay, args.today)
        empty = [wv.cell(r, 1).value.day for r in lay['days'] if not num(wv.cell(r, 2).value)]
        if empty:
            add(4, name, '', f'дней без дохода: {len(empty)} (числа: {", ".join(map(str, empty))})')
    check_repeated_entries(wbf, layouts)
    for ws in wbf.worksheets:
        check_ranges(ws.title, ws)
    banks = [(n, b) for n in ordered if (b := bank_layout(wbv[n]))]
    check_bank(banks, wbf, wbv)
    check_typed_between_formulas(wbf)
    check_circular(wbf)
    check_constants(wbf)
    check_hidden(wbf)
    by_month = {wbv[n].cell(2, 1).value.month: n for n in ordered}
    for name in other:
        check_summary(name, wbf[name], wbv[name], by_month)
    check_headers_and_errors(wbf, wbv)
    charts = check_charts(args.path, layouts)

    print(f'Листы: {", ".join(wbf.sheetnames)}')
    print(f'Распознаны как месяцы: {", ".join(ordered) or "нет"}')
    print(f'Не разобраны как месяцы (смотреть через --dump): {", ".join(other) or "нет"}')
    print(f'Диаграмм: {charts}')
    if not ordered:
        print('ВНИМАНИЕ: структура не распознана. Отсутствие находок ничего не значит, проверяйте вручную.')
    titles = {1: 'Группа 1. Суммы и формулы', 2: 'Группа 2. Даты и дни недели',
              3: 'Группа 3. Понятность', 4: 'Группа 4. Данные для анализа'}
    for key, title in titles.items():
        print(f'\n== {title}: {len(found[key])}')
        for line in found[key]:
            print('  ' + line)


if __name__ == '__main__':
    main()
