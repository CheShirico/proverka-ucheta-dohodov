"""Чтение и проверка checklist.md.

python -I checklist.py check [путь]   проверить формат, код возврата 1 при ошибках
python -I checklist.py list  [путь]   показать пункты (включённые и выключенные)
"""
import io
import pathlib
import re
import sys

DEFAULT = pathlib.Path(__file__).resolve().parent.parent / 'checklist.md'
STATUS = {'включён', 'выключен'}
KIND = {'нарушения', 'наличие'}
AUTO = {'1', '2', '3', '4', 'нет'}
FIELD = re.compile(r'^(Статус|Оценка|Автопроверка|Как проверять):\s*(.*)$')
HEAD = re.compile(r'^## (\d+)\.\s*(.*)$')


def parse(path):
    items, current, key = [], None, None
    for number, raw in enumerate(pathlib.Path(path).read_text(encoding='utf-8').splitlines(), 1):
        line = raw.rstrip()
        head = HEAD.match(line)
        if head:
            current = {'n': int(head.group(1)), 'title': head.group(2).strip(), 'line': number, 'how': []}
            items.append(current)
            key = None
            continue
        if line.startswith('## ') or line == '---':
            current, key = None, None  # шаблон и прочие разделы не считаются пунктами
            continue
        if current is None:
            continue
        field = FIELD.match(line)
        if field and key != 'how':
            key = {'Статус': 'status', 'Оценка': 'kind', 'Автопроверка': 'auto', 'Как проверять': 'how'}[field.group(1)]
            if key == 'how':
                if field.group(2):
                    current['how'].append(field.group(2))
            else:
                current[key] = field.group(2).strip()
        elif key == 'how':
            current['how'].append(line)
    for item in items:
        item['how'] = '\n'.join(item['how']).strip()
    return items


def problems(items):
    found = []
    if not items:
        return ['В файле нет ни одного пункта вида «## 1. Название».']
    seen = set()
    for item in items:
        where = f'пункт {item["n"]} (строка {item["line"]})'
        if item['n'] in seen:
            found.append(f'{where}: номер повторяется')
        seen.add(item['n'])
        if not item['title']:
            found.append(f'{where}: нет названия')
        for key, allowed, name in (('status', STATUS, 'Статус'), ('kind', KIND, 'Оценка'), ('auto', AUTO, 'Автопроверка')):
            value = item.get(key)
            if value is None:
                found.append(f'{where}: нет поля «{name}»')
            elif value not in allowed:
                found.append(f'{where}: «{name}: {value}» не подходит, допустимо: {", ".join(sorted(allowed))}')
        if not item['how']:
            found.append(f'{where}: пустое «Как проверять»')
    numbers = [i['n'] for i in items]
    if numbers != sorted(numbers):
        found.append('номера пунктов должны идти по возрастанию')
    if not any(i.get('status') == 'включён' for i in items):
        found.append('все пункты выключены, проверять нечего')
    return found


def main():
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    args = sys.argv[1:]
    command = args[0] if args else 'check'
    path = pathlib.Path(args[1]) if len(args) > 1 else DEFAULT
    items = parse(path)
    errors = problems(items)
    if command == 'list':
        for item in items:
            mark = '' if item.get('status') == 'включён' else '  [выключен]'
            print(f'{item["n"]}. {item["title"]}  (оценка: {item.get("kind")}, автопроверка: {item.get("auto")}){mark}')
    for text in errors:
        print('ОШИБКА:', text)
    if command == 'check' and not errors:
        enabled = sum(1 for i in items if i.get('status') == 'включён')
        print(f'Чек-лист в порядке: пунктов {len(items)}, включено {enabled}.')
    sys.exit(1 if errors else 0)


if __name__ == '__main__':
    main()
