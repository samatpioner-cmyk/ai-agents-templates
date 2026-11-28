# -*- coding: utf-8 -*-
# Общие функции для лабораторных работ: спецификация книги Excel и документ Word
import json
from pzlib import *

YELLOW = 0x99FFFF   # BGR: светло-жёлтый — ячейки для заполнения студентом
GRAY = 0xF2F2F2     # исходные данные
GREEN = 0xDAEFE2    # результаты в листе «Решение»
HEAD = 0xF2E6D9     # заголовки таблиц

class Sheet:
    def __init__(self, name):
        self.name = name; self.cells = []; self.widths = []; self.valid = []; self.charts = []
    def set(self, a, v=None, f=None, **k):
        c = {"a": a}
        if f is not None: c["f"] = f
        elif v is not None: c["v"] = v
        c.update(k); self.cells.append(c)
    def width(self, col, w): self.widths.append({"c": col, "w": w})
    def to(self): return {"name": self.name, "cells": self.cells, "widths": self.widths, "valid": self.valid, "charts": self.charts}

def save_spec(path, sheets, check=None):
    with open(path, "w", encoding="utf-8") as fh:
        json.dump({"sheets": [s.to() for s in sheets], "check": check}, fh, ensure_ascii=False)

def col(n):
    s = ""
    while n: n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s

def data_sheet(title, heads, rows, note="Данные условные. Номер строки соответствует последней цифре номера зачётной книжки."):
    """Лист «Исходные данные»: заголовки в строке 3, варианты 0–9 в строках 4–13."""
    s = Sheet("Исходные данные")
    s.set("A1", title, b=True, size=12); s.set("A2", note, i=True)
    for j, h in enumerate(["Вариант"] + heads, 1):
        s.set(f"{col(j)}3", h, b=True, wrap=True, border=True, fill=HEAD, center=True)
        s.width(j, 12 if j > 1 else 9)
    for i, r in enumerate(rows):
        for j, v in enumerate([i] + list(r), 1):
            s.set(f"{col(j)}{4 + i}", v, border=True)
    return s

def idx(colno, var="$B$2"):
    c = col(colno)
    return f"=INDEX('Исходные данные'!${c}$4:${c}$13,{var}+1)"

def calc_pair(name, title, layout):
    """Создаёт листы «Задание» и «Решение» по общей раскладке.
    layout — список (адрес, тип, содержимое, формат): тип 'lbl' (подпись), 'head' (заголовок таблицы),
    'data' (формула подстановки исходных данных), 'calc' (расчётная формула)."""
    sheets = []
    for kind in ("Задание", "Решение"):
        s = Sheet(kind)
        s.set("A1", title, b=True, size=12)
        s.set("A2", "Номер варианта (0–9):", b=True); s.set("B2", 0, fill=YELLOW, border=True, b=True, center=True)
        s.valid.append({"a": "B2", "min": 0, "max": 9})
        for a, t, content, fmt in layout:
            if t == "lbl": s.set(a, content, wrap=fmt == "wrap", b=fmt == "b")
            elif t == "head": s.set(a, content, b=True, wrap=True, border=True, fill=HEAD, center=True)
            elif t == "data": s.set(a, f=content, n=fmt or "General", border=True, fill=GRAY)
            elif t == "calc":
                if kind == "Решение": s.set(a, f=content, n=fmt or "0.00", border=True, fill=GREEN)
                else: s.set(a, None, border=True, fill=YELLOW, n=fmt or "0.00")
        sheets.append(s)
    return sheets

def lr_doc(D, *, num, topic, course, goal, comps, results, xlsx, theory, steps, questions, report, lit, answers_fn, data_note):
    D.add(title("ЛАБОРАТОРНАЯ РАБОТА", num, "2 часа", topic, course))
    D.h1("1. ЦЕЛЬ И ФОРМИРУЕМЫЕ РЕЗУЛЬТАТЫ")
    D.p("<b>Цель:</b> " + goal)
    D.p(f"<b>Формируемые результаты ({comps}):</b>"); D.ul(results)
    D.h1("2. ОБОРУДОВАНИЕ И ФАЙЛЫ")
    D.p(f"Компьютер с Microsoft Excel (или совместимым табличным процессором), файл <b>{xlsx}</b>.")
    D.ul(["лист «Исходные данные» — данные 10 вариантов (номер варианта — последняя цифра номера зачётной книжки);",
          "лист «Задание» — рабочий лист студента: после ввода номера варианта в ячейку B2 исходные данные подставляются автоматически (серые ячейки), "
          "жёлтые ячейки студент заполняет формулами;",
          "лист «Решение» — эталонное решение с формулами (зелёные ячейки) для преподавателя. <b>Перед выдачей файла студентам лист «Решение» нужно удалить "
          "или скрыть с защитой книги паролем.</b>"])
    D.p(data_note)
    D.h1("3. КРАТКИЕ ТЕОРЕТИЧЕСКИЕ СВЕДЕНИЯ"); theory(D)
    D.h1("4. ПОРЯДОК ВЫПОЛНЕНИЯ РАБОТЫ"); steps(D)
    D.h1("5. КОНТРОЛЬНЫЕ ВОПРОСЫ"); D.ol(questions)
    D.h1("6. ОТЧЁТ И КРИТЕРИИ ОЦЕНКИ"); report(D)
    D.h1("7. ЛИТЕРАТУРА"); D.ol(DISC["lit_base"] + lit)
    D.add(PAGEBREAK)
    D.h1("ПРИЛОЖЕНИЕ. ОТВЕТЫ ДЛЯ ПРЕПОДАВАТЕЛЯ")
    D.p("Контрольные значения по всем вариантам рассчитаны по формулам листа «Решение» и сверены с ним.")
    answers_fn(D)

REPORT_STD = ["Отчёт сдаётся в виде файла Excel (лист «Задание», заполненный формулами, а не числами) и краткой записки с выводами (1–2 страницы).",
              "«Зачтено» ставится, если: все расчётные ячейки заполнены формулами; значения совпадают с контрольными (допускается расхождение в последнем знаке из-за округления); "
              "построена требуемая диаграмма; выводы обоснованы цифрами; студент отвечает на 2–3 контрольных вопроса."]
