# Проверка после установки шаблонов ИИ-агентов:
# 1) какие места {{ВСТАВЬ: …}} ещё не заполнены (обязательно) и {{ПО ЖЕЛАНИЮ: …}} (можно оставить пустыми — удали строку);
# 2) лежат ли рядом файлы *.шаблон.* — их нужно разобрать вручную;
# 3) работают ли хуки защиты от удаления (пробный запуск без удаления чего-либо).
# Итог: «ПРОШЛО» или «НЕ ПРОШЛО». Запуск: Проверить_заполнение.cmd
import json
import pathlib
import re
import subprocess
import sys

WORK = pathlib.Path(__file__).resolve().parent
HOME = pathlib.Path.home()
FILES = [WORK / "Обо_мне.md", WORK / "CLAUDE.md", WORK / "AGENTS.md",
         HOME / ".claude" / "CLAUDE.md", HOME / ".codex" / "AGENTS.md", HOME / ".dsh" / "AGENTS.md"]
MARK = re.compile(r"\{\{\s*(ВСТАВЬ|ПО ЖЕЛАНИЮ)\s*:?\s*([^}]*)\}\}")
COMMENT = re.compile(r"<!--.*?-->", re.S)


def placeholders(path):
    text = path.read_text("utf-8-sig")
    # комментарии с подсказками не проверяем, но сохраняем номера строк
    text = COMMENT.sub(lambda m: "\n" * m.group(0).count("\n"), text)
    for no, line in enumerate(text.split("\n"), 1):
        for m in MARK.finditer(line):
            yield m.group(1), no, m.group(2).strip()


def run_hook(script, payload):
    """Возвращает решение хука: deny / ask / '' (пропустить) или None, если хука нет."""
    if not script.exists():
        return None
    r = subprocess.run([sys.executable, "-I", "-X", "utf8", str(script)],
                       input=json.dumps(payload).encode("utf-8"), capture_output=True, timeout=60)
    try:
        return json.loads(r.stdout.decode("utf-8")).get("hookSpecificOutput", {}).get("permissionDecision", "")
    except ValueError:
        return ""


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    must, optional = [], []
    print("1. Места для заполнения")
    for f in FILES:
        if not f.exists():
            continue
        for kind, no, hint in placeholders(f):
            (must if kind == "ВСТАВЬ" else optional).append(f"   {f.name}, строка {no}: {hint}")
    if must:
        print(f"   Не заполнено обязательных мест: {len(must)}")
        print("\n".join(must))
    else:
        print("   Все обязательные места заполнены.")
    if optional:
        print(f"   Необязательных мест: {len(optional)} — заполни или удали эти строки:")
        print("\n".join(optional))

    print("\n2. Шаблоны рядом с твоими файлами")
    sides = [p for root in (WORK, HOME / ".claude", HOME / ".codex", HOME / ".dsh", HOME / ".config" / "opencode")
             if root.exists() for p in root.glob("*.шаблон.*")]
    for p in sides:
        print(f"   {p} — перенеси нужное в основной файл, затем удали этот файл сам")
    if not sides:
        print("   Нет.")

    print("\n3. Хуки защиты от удаления (ничего не удаляется — только проверка ответа хука)")
    probe = {"tool_name": "Bash", "tool_input": {"command": "Remove-Item test.txt"}}
    checks = [
        ("Claude Code / OpenCode", HOME / ".claude" / "hooks" / "protect.py", "ask"),
        ("Codex", HOME / ".codex" / "hooks" / "protect_codex.py", "deny"),
        ("DeepSeek Harness", HOME / ".dsh" / "hooks" / "protect_dsh.py", "deny"),
    ]
    bad_hooks = 0
    for name, script, want in checks:
        got = run_hook(script, probe)
        if got is None:
            continue
        ok = got == want
        bad_hooks += not ok
        print(f"   {name}: {'работает' if ok else 'НЕ работает'} (ответ «{got or 'пропустить'}», нужно «{want}»)")

    passed = not must and not bad_hooks
    print("\nИТОГ:", "ПРОШЛО" if passed else "НЕ ПРОШЛО")
    return 0 if passed else 1


if __name__ == "__main__":
    sys.exit(main())
