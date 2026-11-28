"""Чтение таблиц из разных форматов в единый вид: список строк (списков ячеек).

Поддержка: .xlsx/.xlsm (openpyxl), .csv/.tsv/.txt, .docx (таблицы), .json (список объектов).
Старые .xls/.doc: сначала конвертировать (см. to_modern) — нужен установленный Excel/Word.
PDF: не читается здесь — использовать скилл pdf или `pip install pdfplumber`.

CLI:  python -X utf8 read_any.py <файл> [--sheet ИМЯ] [--head 10]
      печатает листы/таблицы, число строк и первые строки — для разведки.
"""
import csv
import json
import subprocess
import sys
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

W = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}


def to_modern(path):
    """Конвертирует .xls -> .xlsx, .doc -> .docx через Excel/Word (Windows COM). Возвращает новый путь."""
    path = Path(path).resolve()
    ext = path.suffix.lower()
    if ext not in ('.xls', '.doc'):
        return path
    out = path.with_suffix('.xlsx' if ext == '.xls' else '.docx')
    if out.exists():
        return out
    if ext == '.xls':
        ps = (f"$a=New-Object -ComObject Excel.Application;$a.DisplayAlerts=$false;"
              f"$w=$a.Workbooks.Open('{path}');$w.SaveAs('{out}',51);$w.Close();$a.Quit()")
    else:
        ps = (f"$a=New-Object -ComObject Word.Application;"
              f"$d=$a.Documents.Open('{path}',$false,$true);$d.SaveAs2('{out}',16);$d.Close();$a.Quit()")
    subprocess.run(['powershell', '-NoProfile', '-Command', ps], check=True)
    return out


def read_tables(path, sheet=None):
    """Возвращает dict: имя_таблицы -> список строк (каждая строка — список значений)."""
    path = to_modern(path)
    ext = path.suffix.lower()
    if ext in ('.xlsx', '.xlsm'):
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        names = [sheet] if sheet else wb.sheetnames
        res = {n: [list(r) for r in wb[n].iter_rows(values_only=True)] for n in names}
        wb.close()
        return res
    if ext in ('.csv', '.tsv', '.txt'):
        raw = path.read_bytes()
        for enc in ('utf-8-sig', 'cp1251'):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        dialect = csv.Sniffer().sniff(text[:5000], delimiters=';,\t|')
        return {path.stem: [row for row in csv.reader(text.splitlines(), dialect)]}
    if ext == '.docx':
        with ZipFile(path) as z:
            root = ET.fromstring(z.read('word/document.xml'))
        res = {}
        for i, tbl in enumerate(root.findall('.//w:tbl', W), 1):
            res[f'таблица{i}'] = [[''.join(t.text or '' for t in c.findall('.//w:t', W))
                                    for c in r.findall('w:tc', W)] for r in tbl.findall('w:tr', W)]
        return res
    if ext == '.json':
        data = json.loads(path.read_text(encoding='utf-8-sig'))
        if isinstance(data, list) and data and isinstance(data[0], dict):
            keys = list(data[0])
            return {path.stem: [keys] + [[d.get(k) for k in keys] for d in data]}
        raise ValueError('JSON: ожидается список объектов')
    raise ValueError(f'Формат не поддерживается: {ext}')


def main():
    args = sys.argv[1:]
    if not args:
        print(__doc__)
        return
    sheet = args[args.index('--sheet') + 1] if '--sheet' in args else None
    head = int(args[args.index('--head') + 1]) if '--head' in args else 5
    for name, rows in read_tables(args[0], sheet).items():
        filled = [r for r in rows if any(v not in (None, '') for v in r)]
        print(f'== {name}: строк {len(rows)} (непустых {len(filled)}), столбцов до {max((len(r) for r in rows), default=0)}')
        for r in filled[:head]:
            print('  ', [v for v in r][:12])


if __name__ == '__main__':
    main()
