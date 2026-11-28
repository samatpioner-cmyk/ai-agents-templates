# -*- coding: utf-8 -*-
# Сборка текста учебного пособия из лекций, ПЗ, ЛР и ФОС в единую разметку book.md
#   python -I -X utf8 compose.py <папка проекта>
# В папке проекта: config.py (распределение по пунктам РП, ссылки, ЛР), content.py (темы РП, введение,
# глоссарий, литература), md\ (результат parse.py), необязательно fixes.py (правки статистики).
# Разметка book.md: "# " тема, "## " пункт РП / раздел темы, "### " подпункт, "{cap}" подпись таблицы,
# "{src}" источник, "{f}" формула, "- " маркер, "N) " нумерация, "{table}"/"{tablex}"…"{/table}",
# "{q}"/"{opt}" тест.
import re, glob, os, random, sys, zipfile
import xml.etree.ElementTree as ET

PROJ = os.path.abspath(sys.argv[1])
sys.path.insert(0, PROJ)
import config as C
from content import TOPICS

MD = os.path.join(PROJ, "md")
def load(prefix):
    f = glob.glob(os.path.join(MD, prefix + "*.md"))
    return open(f[0], encoding="utf-8").read().split("\n") if f else None

def sections(lines, level="# "):
    """Разбить на разделы по заголовкам уровня level -> [(title, [lines])]"""
    out, cur, buf = [], None, []
    for l in lines:
        if l.startswith(level) and not l.startswith(level + "#"):
            if cur is not None or buf: out.append((cur, buf))
            cur, buf = l[len(level):].strip(), []
        else:
            buf.append(l)
    out.append((cur, buf))
    return out

# ---------- Чистка лекционного стиля: общие правила + правила дисциплины из config ----------
DROP_PARA = [r"^Уважаемые студенты", r"^Сегодня ", r"^Подведём итоги", r"^На следующей лекции",
             r"^Покажем методику расчёта", r"^Покажем, как"] + list(getattr(C, "DROP_EXTRA", []))
REPL = [(r"\s*\(ОПК-\d\.\d[^)]*\)", ""), (r"\s*\(ПК-\d\.\d[^)]*\)", ""), (r"\s*\(УК-\d\.\d[^)]*\)", ""),
        (r"\bТема курса\b", "Тема пособия"),
        (r"\s*\(см\. практическое занятие № \d\)", ""),
        (r"В дальнейшем мы будем использовать", "В пособии используются")] + list(getattr(C, "REPL_EXTRA", []))

def clean_para(t):
    for pat in DROP_PARA:
        if re.match(pat, t): return None
    for a, b in REPL: t = re.sub(a, b, t)
    return t

def norm_line(l):
    """Подпись таблицы и источник -> единая разметка"""
    for a, b in REPL: l = re.sub(a, b, l)
    m = re.match(r"^\*\*(Таблица \d+ — .*)\*\*$", l)
    if m: return "{cap} " + m.group(1)
    if re.match(r"^Источник(и)?:", l): return "{src} " + l
    return l

# ---------- Перенумерация таблиц: «Таблица N» исходного файла -> «Таблица тема.номер» ----------
class TableNum:
    def __init__(self, topic): self.topic, self.n, self.titles, self.maps = topic, 0, {}, {"lec": {}, "pz": {}}
    def renumber(self, lines, src, dedupe=False):
        mp = self.maps[src]
        out = []
        skip, skip_src = False, False
        for idx, l in enumerate(lines):
            if skip:
                if l == "{/table}":
                    skip = False
                    skip_src = idx + 1 < len(lines) and lines[idx + 1].startswith("{src}")
                continue
            if skip_src: skip_src = False; continue
            m = re.match(r"^\{cap\} Таблица (\d+) — (.*)$", l)
            if m:
                title = m.group(2).strip().lower()
                if dedupe and title in self.titles:  # такая таблица в теме уже есть — ссылаемся на неё
                    mp[m.group(1)] = self.titles[title]
                    skip = True
                    continue
                self.n += 1
                mp[m.group(1)] = f"{self.topic}.{self.n}"
                self.titles[title] = mp[m.group(1)]
                l = f"{{cap}} Таблица {self.topic}.{self.n} — {m.group(2)}"
            out.append(l)
        return out
    def fix(self, lines, src):
        """Ссылки «табл. 3», «таблице 2 и 4» -> новые номера (карта по исходному файлу)"""
        mp = self.maps[src]
        def one(s):
            def rep(m):
                return m.group(1) + re.sub(r"\d+", lambda k: mp.get(k.group(0), k.group(0)), m.group(2))
            return re.sub(r"(табл\.\s*|таблиц[аеуыи]\s+|таблице\s+)(\d+(?!\.\d|\d)(?:\s*(?:и|,)\s*\d+(?!\.\d|\d))*)", rep, s)
        return [l if l.startswith("{cap}") else one(l) for l in lines]

# ---------- Лекция -> пункты РП ----------
def lecture_parts(n):
    L = load(f"Лекция_{n}_")
    intro, concl, selfq, extra = [], [], [], []
    parts = {k: [] for k in range(1, len(TOPICS[n - 1][1]) + 1)}
    mp = C.MAP[n]
    for title, body in sections(L):
        if title is None: continue
        T = title.upper()
        if T.startswith("ВВЕДЕНИЕ"):
            intro = [norm_line(x) for x in (clean_para(l) for l in body if l.strip()) if x]
        elif T.startswith("ВОПРОСЫ ДЛЯ САМОКОНТРОЛЯ"):   # проверять раньше, чем «ВОПРОС»
            selfq = [re.sub(r"^\d+[.)]\s*", "", l) for l in body if l.strip()]
        elif T.startswith("ВОПРОС"):
            q = int(re.match(r"ВОПРОС\s*(\d+)", T).group(1))   # \s — в заголовках бывает неразрывный пробел
            target = mp.get(f"q{q}")
            for sub_title, sub_body in sections(body, "## "):
                if sub_title is not None:
                    key = re.match(r"(\d+\.\d+)", sub_title).group(1)
                    tgt = mp[key] if key in mp else target
                    if tgt is None: continue
                    parts[tgt].append("### " + re.sub(r"^\d+\.\d+\.\s*", "", sub_title))
                else:
                    tgt = target
                for l in sub_body:
                    for pat, t2 in getattr(C, "SPLIT", {}).get(n, []):
                        if re.match(pat, l): tgt = t2
                    if tgt is None or not l.strip(): continue
                    c = clean_para(l)
                    if c: parts[tgt].append(norm_line(c))
        elif T.startswith("РАСЧЁТНЫЙ ПРИМЕР"):
            for st, sb in sections(body, "## "):
                if st and any(st.startswith(p) for p in getattr(C, "LECT_TASKS", {}).get(n, [])):
                    extra.append((re.sub(r"^Задача \d+\.\s*", "", st), [norm_line(c) for c in (clean_para(l) for l in sb if l.strip()) if c]))
        elif T.startswith("ЗАКЛЮЧЕНИЕ"):
            concl = [norm_line(x) for x in (clean_para(l) for l in body if l.strip()) if x]
    for k, v in parts.items():   # единственный подзаголовок в начале пункта РП лишний
        heads = [x for x in v if x.startswith("### ")]
        if len(heads) == 1 and v and v[0].startswith("### "): parts[k] = v[1:]
    return intro, parts, concl, selfq, extra

# ---------- ПЗ ----------
def pz_parts(n):
    L = load(f"ПЗ_{n}_")
    if not L: return [], [], [], [], [], []
    secs = {}
    for title, body in sections(L):
        if title: secs[re.sub(r"^\d+\.\s*", "", title).upper()] = [l for l in body if l.strip()]
    disc = [re.sub(r"^\d+\)\s*", "", l) for l in secs.get("ВОПРОСЫ ДЛЯ ОБСУЖДЕНИЯ", [])]
    data = [norm_line(l) for l in secs.get("ИСХОДНЫЕ ДАННЫЕ", [])]
    worked = [(norm_line(re.sub(r"^Задача \d+\.\s*", "", st)), [norm_line(l) for l in sb])
              for st, sb in sections(secs.get("ЗАДАЧИ С ОБРАЗЦОМ РЕШЕНИЯ", []), "## ") if st]
    selfsec = sections(secs.get("ЗАДАЧИ ДЛЯ САМОСТОЯТЕЛЬНОГО РЕШЕНИЯ", []), "## ")
    preface = list(selfsec[0][1]) if selfsec and selfsec[0][0] is None else []
    selft = [(norm_line(re.sub(r"^Задача \d+\.\s*", "", st)), [norm_line(l) for l in sb]) for st, sb in selfsec if st]
    ans = [(st, sb) for st, sb in sections(secs.get("ПРИЛОЖЕНИЕ. ОТВЕТЫ ДЛЯ ПРЕПОДАВАТЕЛЯ", []), "## ")
           if st and not st.startswith("Ориентиры")]
    return disc, data, worked, preface, selft, ans

def task_word(s):
    """«задача 1» -> «задание 1» в практических заданиях"""
    rep = {"задача": "задание", "задачи": "задания", "задаче": "заданию", "задачу": "задание",
           "Задача": "Задание", "Задачи": "Задания"}
    return re.sub(r"\b([Зз]адач[аиеу])(\s+(?:№\s*)?\d)", lambda m: rep.get(m.group(1), m.group(1)) + m.group(2), s)

# ---------- ЛР -> задание в Excel ----------
def lr_parts(n):
    L = load(f"ЛР_{n}_")
    if not L: return None
    secs = {}
    for title, body in sections(L):
        if title: secs[re.sub(r"^\d+\.\s*", "", title).upper()] = [l for l in body if l.strip()]
    theory = [l for l in (norm_line(x) for x in secs.get("КРАТКИЕ ТЕОРЕТИЧЕСКИЕ СВЕДЕНИЯ", [])) if not l.startswith("{cap}")]
    ctrl = [re.sub(r"^\d+\)\s*", "", l) for l in secs.get("КОНТРОЛЬНЫЕ ВОПРОСЫ", [])]
    ans = [l for l in secs.get("ПРИЛОЖЕНИЕ. ОТВЕТЫ ДЛЯ ПРЕПОДАВАТЕЛЯ", []) if not l.startswith("Контрольные значения")]
    return theory, ctrl, ans

def lr_data(n):
    """Лист «Исходные данные» книги ЛР -> (показатели, столбцы по вариантам 0–9)"""
    path = glob.glob(os.path.join(C.PZ_DIR, f"ЛР_{n}_*.xlsx"))[0]
    N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    z = zipfile.ZipFile(path)
    ss = ["".join(t.text or "" for t in si.iter(N + "t")) for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter(N + "si")]
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rmap = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
    sh = [s for s in wb.iter(N + "sheet") if s.get("name") == "Исходные данные"][0]
    ws = ET.fromstring(z.read("xl/" + rmap[sh.get(R + "id")].replace("/xl/", "").lstrip("/")))
    rows = []
    for row in ws.iter(N + "row"):
        vals = []
        for c in row.iter(N + "c"):
            v = c.find(N + "v")
            vals.append("" if v is None else (ss[int(v.text)] if c.get("t") == "s" else v.text))
        if any(vals): rows.append(vals)
    head = [r for r in rows if r and r[0] == "Вариант"][0]
    data = rows[rows.index(head) + 1:]
    def fmt(x):
        try:
            f = float(x)
            s = f"{f:,.1f}" if f != int(f) else f"{int(f):,}"
            return s.replace(",", " ").replace(".", ",")
        except ValueError: return x
    return head[1:], [[fmt(r[i]) if i < len(r) else "" for r in data] for i in range(1, len(head))]

# ---------- Тесты из ФОС: варианты ответов перемешиваются, ключи пересчитываются ----------
def fos_tests():
    L = load("ФОС_")
    tests, keys, cur = {}, {}, None
    for l in L:
        m = re.match(r"^\*\*Тема (\d+)\.", l)
        if m: cur = int(m.group(1)); tests[cur] = []; continue
        if re.match(r"^\*\*\d+\. Ключи", l): cur = None
        if cur and l.startswith("| ") and not l.startswith("| **"):
            cells = [c.strip() for c in l.strip("|").split(" | ")]
            if len(cells) < 3: continue
            q, raw = cells[1], cells[2]
            pos, start = [], 0
            for k in "1234":   # варианты в ячейке склеены: «1) …2) …3) …4) …»
                i = raw.find(k + ") ", start); pos.append(i); start = i + 2
            opts = [raw[pos[j] + 3:(pos[j + 1] if j < 3 else len(raw))].strip().rstrip(";") for j in range(4)]
            tests[cur].append([q, opts])
        km = re.match(r"^\| Тема (\d+)\.[^|]*\| (.*) \|$", l)
        if km: keys[int(km.group(1))] = [int(x) for x in km.group(2).split(" | ")]
    rnd, letters, out = random.Random(2026), "абвг", {}
    for t, items in tests.items():
        res = []
        for (q, opts), k in zip(items, keys[t]):
            correct = opts[k - 1]
            order = list(range(4)); rnd.shuffle(order)
            new = [opts[i] for i in order]
            res.append((q, new, letters[new.index(correct)]))
        out[t] = res
    return out

# ================= Сборка =================
B, answers, test_keys = [], [], {}
tests = fos_tests()
for n, (title, subs) in enumerate(TOPICS, 1):
    tn = TableNum(n)
    intro, parts, concl, selfq, extra = lecture_parts(n)
    disc, data, worked, preface, selft, pz_ans = pz_parts(n)

    theory = intro + ([C.CITE_INTRO[n]] if n in getattr(C, "CITE_INTRO", {}) else [])
    for k, s in enumerate(subs, 1):
        theory.append(f"## {n}.{k}. {s}")
        pre, post = getattr(C, "ADD", {}).get((n, k), ([], []))
        m = 0
        for l in pre + parts[k] + post:
            if l.startswith("### "):
                m += 1; l = f"### {n}.{k}.{m}. " + l[4:]
            theory.append(l)
    if concl: theory += ["### Выводы по теме"] + concl
    theory = tn.fix(tn.renumber(theory, "lec"), "lec")

    w = ["## Расчётные задачи с образцом решения"]
    if data:
        w.append("Для решения задач используются следующие исходные данные и формулы.")
        w += tn.renumber(data, "pz", dedupe=True)
    num = 0
    for t, body in worked:
        num += 1; w.append(f"### Задача {num}. {t}"); w += tn.renumber(body, "pz")
    w = tn.fix(w, "pz")
    for t, body in extra:
        num += 1; w.append(f"### Задача {num}. {t}"); w += tn.fix(tn.renumber(body, "lec"), "lec")

    p = ["## Практические задания"] + [task_word(x) for x in preface]
    for i, (t, body) in enumerate(selft, 1):
        p.append(f"**Задание {i}.** " + task_word(t))
        p += [task_word(x) for x in tn.renumber(body, "pz")]
    p = tn.fix(p, "pz")
    q = (["## Вопросы для обсуждения"] + tn.fix([f"{i}) {x}" for i, x in enumerate(disc, 1)], "pz")
         + (tn.fix(["### Вопросы для самоконтроля"] + [f"{i}) {x}" for i, x in enumerate(selfq, 1)], "lec") if selfq else []))

    lr = lr_parts(n)
    if lr and n in getattr(C, "LR", {}):
        theory_lr, ctrl, lr_ans = lr
        info = C.LR[n]
        p += [f"**Задание {len(selft) + 1}** (выполняется в Excel). {info['title']}.", "**Цель:** " + info["goal"],
              "{cap} Таблица 0 — Формулы и функции Excel, используемые в задании"] + theory_lr
        head, cols = lr_data(n)
        g = getattr(C, "LR_GROUPS", {}).get(n)
        if g:
            sp = head.index(g[0])
            groups = [(head[:sp], cols[:sp], g[1]), (head[sp:], cols[sp:], g[2])]
        else:
            groups = [(head, cols, "Исходные данные по вариантам")]
        for h, c, cap in groups:
            p += [f"{{cap}} Таблица 0 — {cap} (данные условные)", "{tablex}",
                  "| **Показатель** | " + " | ".join(f"**{v}**" for v in range(10)) + " |"]
            p += [f"| {name} | " + " | ".join(vals) + " |" for name, vals in zip(h, c)] + ["{/table}"]
        p += ["**Порядок выполнения:**"] + [f"{i}) {s}" for i, s in enumerate(info["steps"], 1)]
        p += ["**Контрольные вопросы:**"] + [f"{i}) {x}" for i, x in enumerate(ctrl, 1)]
        out, refs = [], []
        for l in p:
            if l.startswith("{cap} Таблица 0"):
                tn.n += 1; refs.append(f"{n}.{tn.n}"); l = l.replace("Таблица 0", f"Таблица {n}.{tn.n}")
            out.append(l)
        p = [l.replace("(табл. {t} и {t2})", f"(табл. {refs[-2]} и {refs[-1]})").replace("(табл. {t})", f"(табл. {refs[-1]})") for l in out]
        pz_ans = pz_ans + [(f"Задание {len(selft) + 1} (Excel)", lr_ans)]

    tt = ["## Тестовые задания"]
    for i, (qq, opts, key) in enumerate(tests.get(n, []), 1):
        tt.append(f"{{q}} {i}. {qq}")
        tt += [f"{{opt}} {L_}) {o}" for L_, o in zip("абвг", opts)]
    test_keys[n] = [k for _, _, k in tests.get(n, [])]

    B += [f"# ТЕМА {n}. {title.upper()}"] + theory + q + w + p + tt
    a = []
    for st, sb in pz_ans:
        a.append("**" + re.sub(r"^Задач(а|и)", lambda m: "Задани" + ("е" if m.group(1) == "а" else "я"), st) + "**")
        a += sb
    answers.append((n, a))

B += ["# ОТВЕТЫ К ПРАКТИЧЕСКИМ ЗАДАНИЯМ И КЛЮЧИ К ТЕСТАМ",
      "Ответы приведены по вариантам (номер варианта — последняя цифра номера зачётной книжки). "
      "Допускается расхождение в последнем знаке из-за округления промежуточных результатов."]
for n, a in answers:
    if a: B += [f"## Тема {n}. {TOPICS[n - 1][0]}"] + a
nmax = max((len(v) for v in test_keys.values()), default=0)
if nmax:
    B += ["## Ключи к тестовым заданиям", "{table}", "| **Тема** | " + " | ".join(f"**{i}**" for i in range(1, nmax + 1)) + " |"]
    B += [f"| Тема {n} | " + " | ".join(test_keys[n]) + " |" for n in sorted(test_keys) if test_keys[n]] + ["{/table}"]

if os.path.exists(os.path.join(PROJ, "fixes.py")):   # правки статистики после сверки с первоисточниками
    import fixes
    B = fixes.apply(B)
open(os.path.join(PROJ, "book.md"), "w", encoding="utf-8").write("\n".join(B))
print("book.md: строк", len(B), "знаков", sum(len(x) for x in B))
