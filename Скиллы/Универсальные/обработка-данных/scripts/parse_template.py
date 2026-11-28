"""Шаблон разбора текста «сначала шаблоны, потом ИИ» (на примере строк платежей).

1. Регулярные выражения разбирают типовые строки (обычно 95 %+).
2. Каждая строка получает оценку уверенности 0..1 и причины снижения.
3. Уверенные (>= порога) -> results.json; сомнительные -> review.json.
   Сомнительные Claude смотрит сам (только их, не весь файл) — это и есть экономия токенов.

    python -X utf8 parse_template.py <текст.txt> <папка-вывода> [порог=0.95]

Скопировать в подпапку задачи и заменить PATTERN/score под свой формат.
"""
import json
import re
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path

# Пример строки: "15.11.2026  Иванов Иван Иванович  12 500,00  Оплата за обучение дог. 123/2025"
PATTERN = re.compile(
    r'(?P<date>\d{2}\.\d{2}\.\d{4})\s+'
    r'(?P<payer>[А-ЯЁ][а-яё\-]+(?:\s+[А-ЯЁ][а-яё\-]+){1,2})\s+'
    r'(?P<amount>\d{1,3}(?:[  ]?\d{3})*(?:[.,]\d{2})?)\s+'
    r'(?P<purpose>.+)$'
)
CONTRACT = re.compile(r'(?:дог(?:овор)?\.?\s*№?\s*)(?P<num>[\w\-/]+)', re.IGNORECASE)


def parse_line(line):
    m = PATTERN.search(line.strip())
    if not m:
        return None
    d = m.groupdict()
    try:
        d['amount'] = str(Decimal(d['amount'].replace(' ', '').replace(' ', '').replace(',', '.')).quantize(Decimal('0.01')))
    except InvalidOperation:
        d['amount'] = None
    c = CONTRACT.search(d['purpose'])
    d['contract'] = c.group('num') if c else None
    return d


def score(item):
    s, why = 1.0, []
    if item['amount'] is None:
        s -= 0.6; why.append('сумма не распознана')
    if not item['contract']:
        s -= 0.2; why.append('нет номера договора')
    if len(item['purpose']) < 8:
        s -= 0.2; why.append('короткое назначение')
    return max(0.0, round(s, 2)), why


def main():
    if len(sys.argv) < 3:
        print(__doc__); return
    src, out = Path(sys.argv[1]), Path(sys.argv[2])
    thr = float(sys.argv[3]) if len(sys.argv) > 3 else 0.95
    out.mkdir(parents=True, exist_ok=True)
    ok, review, n = [], [], 0
    for no, line in enumerate(src.read_text(encoding='utf-8-sig').splitlines(), 1):
        if not line.strip():
            continue
        n += 1
        item = parse_line(line)
        if item is None:
            review.append({'line': no, 'text': line, 'score': 0.0, 'why': ['шаблон не подошёл']})
            continue
        sc, why = score(item)
        (ok if sc >= thr else review).append({'line': no, **item, 'score': sc, 'why': why} if sc < thr else {'line': no, **item})
    (out / 'results.json').write_text(json.dumps(ok, ensure_ascii=False, indent=1), encoding='utf-8')
    (out / 'review.json').write_text(json.dumps(review, ensure_ascii=False, indent=1), encoding='utf-8')
    share = len(ok) / n * 100 if n else 0
    print(f'Строк: {n}; разобрано шаблоном уверенно: {len(ok)} ({share:.1f} %); на проверку: {len(review)}')


if __name__ == '__main__':
    main()
