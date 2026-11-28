"""Общие функции проверок. Только чтение исходных документов."""
import hashlib
import json
from decimal import Decimal
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile


def load(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))


def money(value):
    number = Decimal(str(value).replace('\u00a0', '').replace(' ', '').replace(',', '.'))
    if not number.is_finite() or number != number.quantize(Decimal('.01')):
        raise ValueError(f'Некорректная сумма: {value!r}')
    return number


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def doc_tables(path):
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    with ZipFile(path) as archive:
        root = ET.fromstring(archive.read('word/document.xml'))
    return [[[''.join(
        t.text or '' for t in cell.findall('.//w:t', ns))
        for cell in row.findall('w:tc', ns)] for row in table.findall('w:tr', ns)]
        for table in root.findall('.//w:tbl', ns)]


def document_text(path):
    path = Path(path)
    if path.suffix.lower() in ('.md', '.txt'):
        return path.read_text(encoding='utf-8-sig')
    if path.suffix.lower() not in ('.docx', '.pptx'):
        raise ValueError(f'Не поддерживается текстовый формат: {path.suffix}')
    with ZipFile(path) as archive:
        if path.suffix.lower() == '.docx':
            names = ['word/document.xml']
        else:
            import re
            names = sorted((n for n in archive.namelist()
                            if re.fullmatch(r'ppt/slides/slide\d+\.xml', n)),
                           key=lambda n: int(re.search(r'(\d+)\.xml', n).group(1)))
        return '\n'.join(' '.join(node.text or '' for node in ET.fromstring(
            archive.read(name)).iter() if node.tag.endswith('}t')) for name in names)
