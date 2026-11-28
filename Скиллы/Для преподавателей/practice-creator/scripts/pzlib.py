# -*- coding: utf-8 -*-
# Общие функции для практических занятий (HTML -> Word COM, см. html2docx.ps1)

def f(x, d=1):
    s = f"{x:,.{d}f}".replace(",", " ").replace(".", ",")
    return s.replace("-", "−")

def fs(x, d=1):
    """Число со знаком «+» для положительных."""
    return ("+" if x > 0 else "") + f(x, d)

def p(t, cls=""):
    return f'<p class="{cls}">{t}</p>' if cls else f"<p>{t}</p>"

def table(head, rows, cap=None, src=None, small=False):
    h = ""
    if cap: h += p(cap, "cap")
    cls = ' class="sm"' if small else ""
    h += f'<table{cls}><tr>' + "".join(f"<th>{c}</th>" for c in head) + "</tr>"
    for r in rows:
        bold = r and str(r[0]).startswith(("Итого", "Всего"))
        h += "<tr>" + "".join(f'<td{" class=b" if bold else ""}>{c}</td>' for c in r) + "</tr>"
    h += "</table>"
    if src: h += p(src, "src")
    return h

def ul(items):
    return "<ul>" + "".join(f"<li>{i}</li>" for i in items) + "</ul>"

def ol(items):
    return "<ol>" + "".join(f"<li>{i}</li>" for i in items) + "</ol>"

def formula(t):
    return p(t, "f")

PAGEBREAK = '<br clear=all style="page-break-before:always">'

# Данные дисциплины задаются один раз в скрипте темы: set_discipline(...)
DISC = {}

def set_discipline(name, direction, profile, qualification, form, author, lit_base,
                   ministry="МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ",
                   university="«НАЗВАНИЕ ВУЗА»",
                   department="Кафедра ___", city_year="Город, 20__"):
    # Значения по умолчанию — заглушки: передавай свои из раздела «Преподавание» файла Обо_мне.md
    """name — «Б1.О.04 Экономика предприятия (организации)»; direction — «38.04.01 Экономика»;
    lit_base — основная литература из РП (список строк в ГОСТ-оформлении)."""
    DISC.update(name=name, direction=direction, profile=profile, qualification=qualification, form=form,
                author=author, lit_base=lit_base, ministry=ministry, university=university,
                department=department, city_year=city_year)

def title(kind, num, hours, topic, course, extra=None):
    d = DISC
    H = []
    for t in [d["ministry"], "ФЕДЕРАЛЬНОЕ ГОСУДАРСТВЕННОЕ БЮДЖЕТНОЕ ОБРАЗОВАТЕЛЬНОЕ УЧРЕЖДЕНИЕ", "ВЫСШЕГО ОБРАЗОВАНИЯ"]:
        H.append(p(t, "c"))
    H.append(p(f"<b>{d['university']}</b>", "c"))
    H.append(p(d["department"], "c"))
    H.append("<p class=c>&nbsp;</p>" * 2)
    H.append(p(f"<b>{kind} №{num} ({hours})</b>", "c"))
    H.append(p(f"<b>{topic}</b>", "c"))
    if extra: H.append(p(extra, "c"))
    H.append("<p class=c>&nbsp;</p>" * 2)
    for t in [f"Дисциплина: {d['name']}", f"Направление подготовки: {d['direction']}", f"Профиль: {d['profile']}",
              f"Квалификация выпускника: {d['qualification']}", f"Форма обучения: {d['form']}", f"Курс: {course}",
              f"Разработал: {d['author']}"]:
        H.append(p(t, "l"))
    H.append("<p class=c>&nbsp;</p>" * 2)
    H.append(p(d["city_year"], "c"))
    H.append(PAGEBREAK)
    return "\n".join(H)

CSS = """
@page Section1 {size:21.0cm 29.7cm; margin:2.0cm 1.5cm 2.0cm 3.0cm;}
div.Section1 {page:Section1;}
body {font-family:'Times New Roman'; font-size:14pt;}
p {margin:0; text-indent:1.25cm; text-align:justify; line-height:150%; font-size:14pt; font-family:'Times New Roman';}
p.c {text-align:center; text-indent:0;}
p.l {text-align:left; text-indent:0; margin-left:6cm; line-height:120%;}
p.f {text-align:center; text-indent:0; margin:6pt 0;}
p.cap {text-indent:0; text-align:left; margin-top:8pt; line-height:115%;}
p.src {text-indent:0; font-size:12pt; line-height:115%; margin-bottom:8pt;}
h1 {font-family:'Times New Roman'; font-size:14pt; font-weight:bold; text-align:center; margin:14pt 0 8pt 0;}
h2 {font-family:'Times New Roman'; font-size:14pt; font-weight:bold; text-align:left; margin:12pt 0 6pt 0; line-height:150%;}
li {font-family:'Times New Roman'; font-size:14pt; line-height:150%; text-align:justify;}
table {border-collapse:collapse; width:100%; margin:4pt 0;}
th, td {border:1px solid black; padding:1pt 4pt; font-family:'Times New Roman'; font-size:12pt; vertical-align:top; line-height:100%;}
table.sm th, table.sm td {font-size:11pt;}
th {font-weight:bold; text-align:center;}
td.b {font-weight:bold;}
"""

def save(path, parts):
    with open(path, "w", encoding="utf-8") as fh:
        fh.write('<html><head><meta charset="utf-8"><style>' + CSS + '</style></head><body><div class="Section1">'
                 + "\n".join(parts) + "</div></body></html>")


class Doc:
    """Сборщик документа с автоматической нумерацией таблиц."""
    def __init__(self):
        self.parts = []; self.tn = 0
    def add(self, *x):
        self.parts.extend(x)
    def h1(self, t): self.parts.append(f"<h1>{t}</h1>")
    def h2(self, t): self.parts.append(f"<h2>{t}</h2>")
    def p(self, t, cls=""): self.parts.append(p(t, cls))
    def ul(self, items): self.parts.append(ul(items))
    def ol(self, items): self.parts.append(ol(items))
    def formula(self, t): self.parts.append(formula(t))
    def table(self, cap, head, rows, src=None, small=False):
        self.tn += 1
        self.parts.append(table(head, rows, cap=f"Таблица {self.tn} — {cap}", src=src, small=small))
        return self.tn
    def next_tn(self):
        return self.tn + 1
    def save(self, path): save(path, self.parts)


def standard_pz(D, *, num, hours, minutes, topic, course, goal, tasks_list, comps, results, plan, Q,
                data_fn, examples_fn, variants_fn, homework, lit, answers_fn, keys, self_note=None):
    """Единая структура практического занятия."""
    D.add(title("ПРАКТИЧЕСКОЕ ЗАНЯТИЕ", num, hours, topic, course,
                extra=self_note))
    D.h1("1. ЦЕЛЬ, ЗАДАЧИ И ПЛАН ЗАНЯТИЯ")
    D.p("<b>Цель:</b> " + goal)
    D.p("<b>Задачи:</b>"); D.ul(tasks_list)
    D.p(f"<b>Формируемые результаты ({comps}):</b>" if comps else "<b>Ожидаемые результаты:</b>"); D.ul(results)
    D.p(f"<b>План занятия ({minutes} мин):</b>")
    D.add(table(["Этап", "Содержание", "Время, мин"], [[str(i + 1), a, b] for i, (a, b) in enumerate(plan)], small=True))
    D.p("<b>Оснащение:</b> конспект лекции, калькулятор или Excel, раздаточный материал с исходными данными (раздел 3).")
    D.h1("2. ВОПРОСЫ ДЛЯ ОБСУЖДЕНИЯ"); D.ol(Q)
    D.h1("3. ИСХОДНЫЕ ДАННЫЕ"); data_fn(D)
    D.h1("4. ЗАДАЧИ С ОБРАЗЦОМ РЕШЕНИЯ"); examples_fn(D)
    D.add(PAGEBREAK)
    D.h1("5. ЗАДАЧИ ДЛЯ САМОСТОЯТЕЛЬНОГО РЕШЕНИЯ")
    D.p("Вариант определяется по последней цифре номера зачётной книжки (0–9). Данные условные.")
    variants_fn(D)
    D.h1("6. ЗАДАНИЕ ДЛЯ САМОСТОЯТЕЛЬНОЙ РАБОТЫ"); D.ol(homework)
    D.h1("7. ЛИТЕРАТУРА И ИСТОЧНИКИ ДАННЫХ"); D.ol(DISC["lit_base"] + lit)
    D.add(PAGEBREAK)
    D.h1("ПРИЛОЖЕНИЕ. ОТВЕТЫ ДЛЯ ПРЕПОДАВАТЕЛЯ")
    D.h2("Ориентиры ответов на вопросы для обсуждения"); D.ol(keys)
    answers_fn(D)
