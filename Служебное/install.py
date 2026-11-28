# Установщик комплекта «Шаблоны ИИ-агентов»: раскладывает правила, хуки, агента и скиллы
# по папкам Claude Code, Codex, OpenCode и DeepSeek Harness.
#
# Безопасность:
# - ничего не удаляет;
# - перед заменой файла кладёт старую версию в ~/ИИ-шаблоны_резервные_копии/<дата-время>/;
# - ваши CLAUDE.md, AGENTS.md, Обо_мне.md, opencode.json не перезаписывает: рядом кладёт *.шаблон.*;
# - настройки хуков (settings.json, hooks.json) дополняет, а не заменяет;
# - ваш список protected_names.txt не трогает.
#
# Запуск: Установить.cmd (или python -I -X utf8 install.py)
# Параметры: --dry (только показать), --yes (все ответы по умолчанию), --work <папка>,
#            --home <папка> (только для проверки установщика на тестовой папке).
import datetime
import json
import os
import pathlib
import re
import shutil
import sys

PKG = pathlib.Path(__file__).resolve().parent.parent          # корень комплекта
TEXT_EXT = {".md", ".json", ".py", ".js", ".yml", ".yaml", ".toml", ".txt", ".ps1", ".cmd", ".cjs", ".css"}
SKIP_PARTS = {"__pycache__", "node_modules", ".cache"}
BOM = b"\xef\xbb\xbf"

# Латинские имена скиллов для DeepSeek Harness и OpenCode (там имя — только латиница и дефис)
EN = {
    "план-большой-задачи": "large-task-plan", "экономия-контекста": "context-economy",
    "запомнить-приём": "remember-technique", "ревизия-скиллов": "skill-review",
    "обработка-данных": "data-processing", "исследование-с-источниками": "source-backed-research",
    "обзор-литературы": "literature-review", "написание-статьи": "academic-article",
    "рецензия-статьи": "article-review", "голос-автора": "author-voice",
    "маркетинг-курса": "course-marketing", "seo-курса": "course-seo",
    "проверка-идеи": "idea-validation", "дизайн-направление": "design-direction",
    "шлифовка-интерфейса": "ui-polish", "доступность-интерфейса": "ui-accessibility",
    "аудит-кнопок": "button-audit", "проверка-в-браузере": "browser-qa",
    "веб-слайды": "web-slides", "маним-видео": "manim-video", "демо-видео-игры": "game-demo-video",
    "планирование-производства": "production-planning", "управление-запасами": "inventory-management",
}


def ask(question, default, auto):
    """Вопрос да/нет. Пустой ответ — вариант по умолчанию."""
    if auto:
        return default
    hint = "[Д/н]" if default else "[д/Н]"
    while True:
        a = input(f"{question} {hint}: ").strip().lower()
        if not a:
            return default
        if a in ("д", "да", "y", "yes"):
            return True
        if a in ("н", "нет", "n", "no"):
            return False


class Installer:
    def __init__(self, home, work, dry):
        self.home, self.work, self.dry = home, work, dry
        stamp = datetime.datetime.now().strftime("%Y-%m-%d_%H%M%S")
        self.backup = home / "ИИ-шаблоны_резервные_копии" / stamp
        self.tokens = {
            "__HOME_WIN__": str(home), "__WORK_WIN__": str(work),
            "__HOME__": home.as_posix(), "__WORK__": work.as_posix(),
        }
        self.log = {"новый": [], "обновлён": [], "без изменений": [], "шаблон рядом": [], "дополнен": [], "оставлен": []}

    # --- подготовка содержимого ---
    def render(self, src):
        data = src.read_bytes()
        if src.suffix.lower() not in TEXT_EXT:
            return data
        bom = data.startswith(BOM)
        text = data[len(BOM):].decode("utf-8") if bom else data.decode("utf-8")
        for k, v in self.tokens.items():
            text = text.replace(k, v)
        return (BOM if bom else b"") + text.encode("utf-8")

    # --- запись с резервной копией ---
    def _backup(self, dst):
        try:
            rel = dst.relative_to(self.home)
        except ValueError:
            rel = pathlib.Path(*dst.parts[1:])            # путь без диска
        b = self.backup / rel
        b.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(dst, b)

    def _write(self, dst, data, kind):
        self.log[kind].append(dst)
        if self.dry:
            return
        dst.parent.mkdir(parents=True, exist_ok=True)
        dst.write_bytes(data)

    def put(self, src, dst, data=None):
        """Обычный файл: новый — создать; другой — сохранить копию старого и заменить."""
        data = self.render(src) if data is None else data
        if dst.exists():
            if dst.read_bytes() == data:
                self.log["без изменений"].append(dst)
                return
            if not self.dry:
                self._backup(dst)
            self._write(dst, data, "обновлён")
        else:
            self._write(dst, data, "новый")

    def put_personal(self, src, dst):
        """Личный файл (правила, Обо мне): существующий не трогаем, шаблон кладём рядом."""
        data = self.render(src)
        if not dst.exists():
            return self._write(dst, data, "новый")
        if dst.read_bytes() == data:
            return self.log["без изменений"].append(dst)
        side = dst.with_name(dst.stem + ".шаблон" + dst.suffix)
        if side.exists() and side.read_bytes() != data and not self.dry:
            self._backup(side)
        self._write(side, data, "шаблон рядом")

    def keep_existing(self, src, dst):
        """Файл пользователя, который не меняем никогда (например, список защищённых имён)."""
        if dst.exists():
            self.log["оставлен"].append(dst)
        else:
            self._write(dst, self.render(src), "новый")

    def merge_hooks(self, src, dst):
        """settings.json / hooks.json: добавить наши хуки к имеющимся, остальное не менять."""
        tpl = json.loads(self.render(src).decode("utf-8"))
        if not dst.exists():
            return self._write(dst, (json.dumps(tpl, ensure_ascii=False, indent=2) + "\n").encode("utf-8"), "новый")
        try:
            cur = json.loads(dst.read_text("utf-8-sig") or "{}")
        except ValueError:
            side = dst.with_name(dst.stem + ".шаблон" + dst.suffix)
            return self._write(side, self.render(src), "шаблон рядом")
        hooks = cur.setdefault("hooks", {})
        changed = False
        for event, groups in tpl.get("hooks", {}).items():
            have = hooks.setdefault(event, [])
            have_cmds = {h.get("command") for g in have for h in g.get("hooks", [])}
            for g in groups:
                if all(h.get("command") in have_cmds for h in g.get("hooks", [])):
                    continue
                have.append(g)
                changed = True
        if not changed:
            return self.log["без изменений"].append(dst)
        if not self.dry:
            self._backup(dst)
        self._write(dst, (json.dumps(cur, ensure_ascii=False, indent=2) + "\n").encode("utf-8"), "дополнен")

    def merge_deps(self, src, dst):
        """package.json OpenCode: добавить нужные зависимости, остальные оставить."""
        tpl = json.loads(src.read_text("utf-8"))
        if not dst.exists():
            return self._write(dst, src.read_bytes(), "новый")
        cur = json.loads(dst.read_text("utf-8-sig") or "{}")
        deps = cur.setdefault("dependencies", {})
        missing = {k: v for k, v in tpl["dependencies"].items() if k not in deps}
        if not missing:
            return self.log["без изменений"].append(dst)
        deps.update(missing)
        if not self.dry:
            self._backup(dst)
        self._write(dst, (json.dumps(cur, ensure_ascii=False, indent=2) + "\n").encode("utf-8"), "дополнен")

    def skills(self, groups, dst_root, latin):
        """Скопировать скиллы. latin=True — латинская папка и имя (Harness, OpenCode)."""
        for group in groups:
            for skill in sorted(p for p in group.iterdir() if (p / "SKILL.md").exists()):
                name = EN.get(skill.name, skill.name) if latin else skill.name
                for f in sorted(skill.rglob("*")):
                    rel = f.relative_to(skill)
                    if f.is_dir() or any(p in SKIP_PARTS for p in rel.parts) or f.suffix == ".pyc":
                        continue
                    data = None
                    if latin and rel.as_posix() == "SKILL.md":
                        t = f.read_text("utf-8")
                        t = re.sub(r"^name:.*$", f"name: {name}", t, count=1, flags=re.M)
                        data = t.encode("utf-8")
                    self.put(f, dst_root / name / rel, data)


def main():
    args = sys.argv[1:]
    dry, auto = "--dry" in args, "--yes" in args
    home = pathlib.Path(args[args.index("--home") + 1]) if "--home" in args else pathlib.Path.home()
    default_work = home / "Desktop" / "ИИ-работа"

    print("Установка шаблонов ИИ-агентов" + (" — ПРОБНЫЙ ЗАПУСК, ничего не записывается" if dry else ""))
    print("Ничего не удаляется. Старые версии заменяемых файлов сохраняются в резервную копию.\n")
    if "--work" in args:
        work = pathlib.Path(args[args.index("--work") + 1])
    elif auto:
        work = default_work
    else:
        w = input(f"Рабочая папка для задач с ИИ (Enter — {default_work}): ").strip().strip('"')
        work = pathlib.Path(w) if w else default_work
    work = work.resolve()

    P = PKG / "Скиллы"
    teacher = ask("Установить скиллы для преподавателей (лекции, практикумы, пособия)?", False, auto)
    groups = [P / "Универсальные"] + ([P / "Для преподавателей"] if teacher else [])
    codex = ask("Установить для Codex?", (home / ".codex").exists(), auto)
    opencode = ask("Установить для OpenCode?", (home / ".config" / "opencode").exists(), auto)
    harness = ask("Установить для DeepSeek Harness?", (home / ".dsh").exists(), auto)
    print()

    I = Installer(home, work, dry)
    W, G = PKG / "Рабочая_папка", PKG / "Глобальные"

    # Рабочая папка
    for n in ("Обо_мне.md", "CLAUDE.md", "AGENTS.md"):
        I.put_personal(W / n, work / n)
    I.merge_hooks(W / ".claude" / "settings.json", work / ".claude" / "settings.json")
    for n in ("pre_compact_checkpoint.py", "session_start_context.py"):
        I.put(W / ".claude" / "hooks" / n, work / ".claude" / "hooks" / n)
    for n in ("Проверить_заполнение.cmd", "Проверить_заполнение.py"):
        I.put(W / n, work / n)

    # Claude Code (всегда)
    C = home / ".claude"
    I.put_personal(G / "claude" / "CLAUDE.md", C / "CLAUDE.md")
    I.merge_hooks(G / "claude" / "settings.json", C / "settings.json")
    for n in ("protect.py", "check_after_edit.py"):
        I.put(G / "claude" / "hooks" / n, C / "hooks" / n)
    I.keep_existing(G / "claude" / "hooks" / "protected_names.txt", C / "hooks" / "protected_names.txt")
    I.put(G / "claude" / "agents" / "plan-challenger.md", C / "agents" / "plan-challenger.md")
    I.skills(groups, C / "skills", latin=False)

    if codex:
        X = home / ".codex"
        I.put_personal(G / "codex" / "AGENTS.md", X / "AGENTS.md")
        I.merge_hooks(G / "codex" / "hooks.json", X / "hooks.json")
        I.put(G / "claude" / "hooks" / "protect.py", X / "hooks" / "protect.py")
        I.put(G / "codex" / "hooks" / "protect_codex.py", X / "hooks" / "protect_codex.py")
        I.put(G / "codex" / "agents" / "plan-challenger.toml", X / "agents" / "plan-challenger.toml")
        I.skills(groups, home / ".agents" / "skills", latin=False)

    if opencode:
        O = home / ".config" / "opencode"
        I.put_personal(G / "opencode" / "opencode.json", O / "opencode.json")
        I.put(G / "opencode" / "plugin" / "claude-hooks.js", O / "plugin" / "claude-hooks.js")
        I.put(G / "opencode" / "agent" / "plan-challenger.md", O / "agent" / "plan-challenger.md")
        I.merge_deps(G / "opencode" / "package.json", O / "package.json")
        I.put(G / "opencode" / "Сохранить_ключ_Яндекса.ps1", O / "Сохранить_ключ_Яндекса.ps1")
        I.skills(groups, O / "skills", latin=True)

    if harness:
        D = home / ".dsh"
        I.put_personal(G / "deepseek-harness" / "AGENTS.md", D / "AGENTS.md")
        I.merge_hooks(G / "deepseek-harness" / "hooks" / "hooks.json", D / "hooks" / "hooks.json")
        I.put(G / "claude" / "hooks" / "protect.py", D / "hooks" / "protect.py")
        I.put(G / "codex" / "hooks" / "protect_codex.py", D / "hooks" / "protect_codex.py")
        I.put(G / "deepseek-harness" / "hooks" / "protect_dsh.py", D / "hooks" / "protect_dsh.py")
        for n in ("package.json", "cordis.patch.yml"):
            I.put(G / "deepseek-harness" / "bundle" / n, D / "hooks" / "bundle" / n)
        I.skills(groups, D / "skills", latin=True)

    # Отчёт
    for kind, files in I.log.items():
        if not files:
            continue
        print(f"{kind}: {len(files)}")
        if kind in ("шаблон рядом", "дополнен", "оставлен") or len(files) <= 12:
            for f in files:
                print("   ", f)
    if I.backup.exists():
        print(f"\nСтарые версии заменённых файлов: {I.backup}")
    print(f"""
ЧТО ДАЛЬШЕ
1. Открой {work / 'Обо_мне.md'} и заполни места {{{{ВСТАВЬ: …}}}}.
2. Запусти {work / 'Проверить_заполнение.cmd'} — он покажет, что осталось, и проверит хуки.""")
    if I.log["шаблон рядом"]:
        print("3. Рядом с твоими файлами лежат *.шаблон.* — перенеси из них нужное вручную (или попроси агента).")
    if codex:
        print("•  Codex: «Настройки → Хуки» — одобри хук protect_codex.py, иначе он не запустится.")
    if opencode:
        print("•  OpenCode: запусти Сохранить_ключ_Яндекса.ps1 из ~/.config/opencode, если работаешь через Yandex AI Studio.")
    if harness:
        print(f"•  Harness: в новом чате попроси «Установи бандл через plugin_manager, action install_bundle, target {home / '.dsh' / 'hooks' / 'bundle'}».")
    print("•  Открывай агента в рабочей папке — тогда действуют все правила.")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nОстановлено. Ничего не удалено.")
