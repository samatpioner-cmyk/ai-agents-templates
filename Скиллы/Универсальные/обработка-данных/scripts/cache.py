"""Кэш результатов обработки файла по хешу СОДЕРЖИМОГО (SHA-256).

Тот же файл (даже переименованный/перемещённый) не обрабатывается повторно;
изменённый файл — обрабатывается заново автоматически. Битый кэш = промах, не ошибка.

    from cache import cached
    rows = cached(r'C:\\...\\Выгрузка.xlsx', parse_export, version='v2')

version — менять при изменении логики разбора (иначе вернётся старый результат).
Кэш лежит в папке .cache рядом с файлом (или cache_dir=...). Результат должен быть JSON-совместимым.
"""
import hashlib
import json
from pathlib import Path


def file_hash(path, chunk=1 << 20):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for block in iter(lambda: f.read(chunk), b''):
            h.update(block)
    return h.hexdigest()


def cached(path, func, version='v1', cache_dir=None, log=True):
    path = Path(path)
    cdir = Path(cache_dir) if cache_dir else path.parent / '.cache'
    key = f'{file_hash(path)}_{func.__name__}_{version}'
    target = cdir / f'{key}.json'
    if target.exists():
        try:
            data = json.loads(target.read_text(encoding='utf-8'))
            if log:
                print(f'[кэш] взято: {path.name} ({key[:10]}…)')
            return data
        except (json.JSONDecodeError, OSError):
            pass  # битый кэш — пересчитать
    result = func(path)
    cdir.mkdir(parents=True, exist_ok=True)
    target.write_text(json.dumps(result, ensure_ascii=False, default=str), encoding='utf-8')
    if log:
        print(f'[кэш] обработано и сохранено: {path.name} ({key[:10]}…)')
    return result
