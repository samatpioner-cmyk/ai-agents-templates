"""Проверка связанного учебного комплекта по паспорту JSON. Код выхода 0/1.

Скрипт проверяет файлы, связи и пересчёт задач. Педагогическую оценку он не заменяет.
"""
import argparse
import sys
from decimal import Decimal
from pathlib import Path
from common import load, document_text, digest


def check(manifest, root):
    errors, texts = [], {}
    files = manifest['files']
    required = manifest.get('required', [])
    if not required or len(required) != len(set(required)):
        errors.append('Не задан однозначный состав комплекта')
    for role in required:
        if role not in files:
            errors.append(f'Нет обязательной части: {role}')
    for role, spec in files.items():
        path = (root / spec['path']).resolve()
        if not path.is_file():
            errors.append(f'Нет файла {role}: {path}')
            continue
        if spec.get('sha256') != digest(path):
            errors.append(f'Файл {role} изменен после проверки или нет sha256')
        texts[role] = ' '.join(document_text(path).split())
    coverage = manifest.get('coverage', [])
    if not coverage:
        errors.append('Нет карты соответствия тем/результатов обучения')
    for item in coverage:
        locations = item.get('locations', {})
        if not item.get('id') or not locations:
            errors.append('Пустой элемент карты соответствия')
        for role in required:
            if role not in locations:
                errors.append(f"{item.get('id')}: нет связи с {role}")
        for role, anchor in locations.items():
            if role not in texts or not anchor.strip() or ' '.join(anchor.split()) not in texts[role]:
                errors.append(f"{item.get('id')}: фрагмент не найден в {role}")
    tasks = manifest.get('tasks', [])
    task_ids = set()
    for task in tasks:
        if task['id'] in task_ids:
            errors.append(f"Повтор задачи/варианта {task['id']}")
        task_ids.add(task['id'])
        for field, role in (('condition_anchor', 'practice'), ('answer_anchor', 'answers')):
            anchor = task.get(field, '')
            if not anchor or ' '.join(anchor.split()) not in texts.get(role, ''):
                errors.append(f"Задача {task['id']}: не найден {field}")
        nodes = {}
        for name, value in task.get('inputs', {}).items():
            nodes[name] = Decimal(str(value))
            if not nodes[name].is_finite():
                raise ValueError('Нечисловое входное значение')
            anchor = task.get('input_anchors', {}).get(name, '')
            if not anchor or ' '.join(anchor.split()) not in texts.get('practice', ''):
                errors.append(f"Задача {task['id']}: вход {name} не связан с условием")
            if str(value).replace('.', ',') not in anchor.replace('.', ',').replace(' ', ''):
                errors.append(f"Задача {task['id']}: число {name} не совпало с фрагментом условия")
        for step in task.get('steps', []):
            operands = [nodes[name] for name in step['args']]
            op = step['op']
            if op == 'add': result = sum(operands, Decimal(0))
            elif op == 'mul':
                result = Decimal(1)
                for value in operands: result *= value
            elif op == 'sub' and len(operands) == 2: result = operands[0] - operands[1]
            elif op == 'div' and len(operands) == 2: result = operands[0] / operands[1]
            else: raise ValueError(f'Неподдерживаемая операция: {op}')
            if step['name'] in nodes:
                raise ValueError('Повтор имени расчетного значения')
            nodes[step['name']] = result
        for answer in task.get('checks', []):
            expected = Decimal(str(answer['expected']))
            tolerance = Decimal(str(answer.get('tolerance', '0')))
            if not expected.is_finite() or not tolerance.is_finite() or tolerance < 0:
                raise ValueError('Неверный ответ/допуск')
            if abs(nodes[answer['value']] - expected) > tolerance:
                errors.append(f"Задача {task['id']}: неверный ответ {answer['value']}")
            # Ожидаемое число должно быть связано с готовым ответом, а не только с JSON.
            anchor = answer.get('answer_text', '')
            if not anchor or anchor not in texts.get('answers', ''):
                errors.append(f"Задача {task['id']}: число ответа не найдено в файле")
            number = str(answer['expected']).replace('.', ',')
            if number not in anchor.replace('.', ',').replace(' ', ''):
                errors.append(f"Задача {task['id']}: текст ответа не содержит ожидаемое число")
        if task.get('kind') == 'numeric' and (not task.get('steps') or not task.get('checks')):
            errors.append(f"Задача {task['id']}: нет независимого пересчета")
        if task.get('kind') not in ('numeric', 'qualitative'):
            errors.append(f"Задача {task['id']}: неизвестный тип")
    if 'practice' in required and not tasks:
        errors.append('Нет перечня задач и вариантов')
    if manifest.get('expected_task_ids') != [x['id'] for x in tasks]:
        errors.append('Задачи/варианты не совпадают с утвержденным перечнем')
    review = manifest.get('review', {})
    for aspect in ('program', 'terms_units', 'conditions_answers', 'sources', 'visual'):
        record = review.get(aspect, {})
        if record.get('status') != 'passed' or not record.get('evidence', '').strip():
            errors.append(f'Не завершена содержательная/визуальная проверка: {aspect}')
    return errors


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('manifest')
    args = parser.parse_args()
    try:
        path = Path(args.manifest).resolve()
        errors = check(load(path), path.parent)
        print('НЕ ПРОШЛО' if errors else 'ПРОШЛО')
        print('Автопроверка связей и расчетов; содержательная и визуальная оценки — по зафиксированным свидетельствам.')
        for error in errors:
            print('ОШИБКА:', error)
        return int(bool(errors))
    except Exception as error:
        print('НЕ ПРОШЛО:', error)
        return 1


if __name__ == '__main__':
    sys.exit(main())
