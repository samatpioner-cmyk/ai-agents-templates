# Проверка собранной лекции .docx без Word (когда рендер PDF недоступен).
# Запуск: python -I -X utf8 scripts/check_docx.py "<L.docx>"
# Отвечает «прошло / не прошло»: остатки разметки, таблицы, рисунки, стили, поля, номера страниц.
import sys
import re
import docx

PATH = sys.argv[1]
d = docx.Document(PATH)
problems = []

paras = d.paragraphs
text = '\n'.join(p.text for p in paras)

# 1. Остатки разметки
for mark in ('**', '[IMG', '#c ', '#C ', '#l ', '#sp', '[PB]', '|'):
    if mark in text:
        problems.append('в тексте осталась разметка: ' + mark)
for p in paras:
    if p.text.lstrip().startswith('#'):
        problems.append('заголовок не распознан: ' + p.text[:40])

# 2. Обязательные разделы и объём
h1 = [p.text for p in paras if p.style.name == 'Heading 1']
h2 = [p.text for p in paras if p.style.name == 'Heading 2']
if not h1:
    problems.append('нет ни одного заголовка 1 уровня')
if len(h1) < 10:
    problems.append('мало разделов (заголовков 1 уровня): %d' % len(h1))

# 3. Таблицы и рисунки
if len(d.tables) == 0:
    problems.append('нет таблиц')
for i, t in enumerate(d.tables, 1):
    if len(t.rows[0].cells) < 2:
        problems.append('таблица %d: меньше двух колонок' % i)
if len(d.inline_shapes) == 0:
    print('предупреждение: рисунков нет (если они нужны по плану — добавить)')

# 4. Оформление
s = d.sections[0]
for name, got, want in (('верхнее поле', s.top_margin.cm, 2.0), ('нижнее поле', s.bottom_margin.cm, 2.0),
                        ('левое поле', s.left_margin.cm, 3.0), ('правое поле', s.right_margin.cm, 1.5)):
    if abs(got - want) > 0.05:
        problems.append('%s %.2f см вместо %.1f' % (name, got, want))

n = d.styles['Normal']
if n.font.name != 'Times New Roman':
    problems.append('основной шрифт ' + str(n.font.name))
if round(n.font.size.pt) != 14:
    problems.append('размер основного шрифта %s вместо 14' % n.font.size.pt)
if int(n.paragraph_format.alignment) != 3:
    problems.append('основной текст не по ширине')
if abs(n.paragraph_format.first_line_indent.cm - 1.25) > 0.02:
    problems.append('абзацный отступ %.2f см вместо 1,25' % n.paragraph_format.first_line_indent.cm)

# 5. Номер страницы
if 'PAGE' not in s.footer.paragraphs[0]._p.xml:
    problems.append('в нижнем колонтитуле нет поля номера страницы')

# 6. Итог
print('разделов 1 уровня: %d, подразделов: %d, таблиц: %d, рисунков: %d, знаков: %d'
      % (len(h1), len(h2), len(d.tables), len(d.inline_shapes), len(text)))

if problems:
    print('НЕ ПРОШЛО:')
    for p in problems:
        print(' -', p)
    sys.exit(1)
print('ПРОШЛО')
