# -*- coding: utf-8 -*-
# Автопроверки book.md перед сборкой Word
#   python -I -X utf8 check.py <папка проекта>
# 1) ссылки «табл. X.Y» указывают на существующие таблицы своей темы;
# 2) не осталось лекционных оборотов и ссылок на лекции/занятия;
# 3) не осталось ссылок на СМИ в строках-источниках (если статистика уже сверена);
# 4) строки «Источник…» с датами имеют ссылку на список литературы [@...].
import re, sys, os
L = open(os.path.join(sys.argv[1], "book.md"), encoding="utf-8").read().split("\n")
caps = set(re.findall(r"\{cap\} Таблица (\d+\.\d+)", "\n".join(L)))
problems = 0
def bad(i, what, l):
    global problems
    problems += 1
    print(f"{i}: {what} | {l[:160]}")

topic = 0
lect = re.compile(r"(?i)(?<![а-яё])(мы|нам|нас|наш[а-яё]*)(?![а-яё])|(?<![а-яё])лекци|на занятии|практическ\w* занят|лабораторн\w* работ|ОПК-\d\.\d|в конце лекции")
media = re.compile(r"Интерфакс|Ведомост|Агроинвестор|АиФ|RuNews|Глобал56|Светич|ГлавПахарь|ПРАЙМ|РБК|Агроэксперт|Поле\.|Реальное время|Fomag|ТАСС|Известия")
for i, l in enumerate(L, 1):
    m = re.match(r"^# ТЕМА (\d+)", l)
    if m: topic = int(m.group(1))
    if not l.startswith("{cap}"):
        for m in re.finditer(r"(табл\.\s*|таблиц[аеуыи]\s+|таблице\s+)(\d+(?:\.\d+)?(?:\s*(?:и|,)\s*\d+(?:\.\d+)?)*)", l):
            for num in re.findall(r"\d+(?:\.\d+)?", m.group(2)):
                if num not in caps or not num.startswith(f"{topic}."):
                    bad(i, f"ссылка на таблицу {num}", l)
    if topic and not l.startswith(("{table}", "|")) and lect.search(l):
        bad(i, "лекционный оборот", l)
    if l.startswith("{src}") and media.search(l):
        bad(i, "источник — СМИ", l)
    if l.startswith("{src}") and re.search(r"\d{2}\.\d{2}\.\d{4}|\b20\d\d\b", l) and "[@" not in l:
        bad(i, "источник без ссылки [@]", l)
print("замечаний:", problems)
