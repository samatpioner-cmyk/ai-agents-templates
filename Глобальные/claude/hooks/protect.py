# Хук PreToolUse: защита от удаления и от правки исходников.
# - Удаление (файлы, папки, содержимое) -> спросить пользователя.
# - Правка/перезапись исходников -> запрет. Исходники — файлы, в пути которых есть
#   строка из ~/.claude/hooks/protected_names.txt (по строке на имя; один список для всех агентов).
# При любой ошибке самого хука действие пропускается, чтобы не ломать работу.
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))


def load_names():
    """Части имён защищённых файлов (без учёта регистра). Пустые строки и # — пропускаются.
    Список один на все агенты: ~/.claude/hooks/protected_names.txt (или файл рядом с хуком)."""
    for folder in (HERE, os.path.join(os.path.expanduser("~"), ".claude", "hooks")):
        try:
            with open(os.path.join(folder, "protected_names.txt"), encoding="utf-8-sig") as f:
                return [s.strip().lower() for s in f if s.strip() and not s.lstrip().startswith("#")]
        except OSError:
            continue
    return []


PROTECTED_NAMES = load_names()

# Команды удаления в PowerShell, cmd, bash и Python
DELETE_RE = re.compile(
    r"(?<![\w-])("
    r"remove-item|ri|rm|del|erase|rd|rmdir|unlink|shred|clear-content|clear-item|clear-recyclebin"
    r")(?![\w-])"
    r"|\bgit\s+(rm|clean)\b"
    r"|\bfind\b.*\s-delete\b"
    r"|\bos\.(remove|unlink|rmdir|removedirs)\s*\("
    r"|\bshutil\.rmtree\s*\("
    r"|\.unlink\s*\(|\.rmdir\s*\("
    r"|\[(system\.)?io\.(file|directory)\]::delete",
    re.IGNORECASE,
)

# Команды, которые меняют файл (для исходников)
WRITE_RE = re.compile(
    r"(?<![\w-])(set-content|add-content|out-file|move-item|rename-item|mv|ren|move|tee|copy-item|cpi|copy|cp|xcopy|robocopy)(?![\w-])"
    r"|>|\.save\s*\(|\.write_(text|bytes)\s*\(|open\s*\([^)]*['\"][wa]",
    re.IGNORECASE,
)

PROTECTED_REASON = "Исходники менять и удалять нельзя (список — в protected_names.txt рядом с хуком). Работай с копией."


def is_protected_path(path):
    """Путь указывает на исходник: в нём есть строка из protected_names.txt."""
    p = path.replace("/", "\\").lower()
    return any(n in p for n in PROTECTED_NAMES)


def mentions_protected(text):
    t = text.lower()
    return any(n in t for n in PROTECTED_NAMES)


def decide(kind, reason):
    print(json.dumps({
        "hookSpecificOutput": {
            "hookEventName": "PreToolUse",
            "permissionDecision": kind,
            "permissionDecisionReason": reason,
        }
    }))
    sys.exit(0)


def main():
    data = json.loads(sys.stdin.buffer.read().decode("utf-8"))
    tool = data.get("tool_name", "")
    inp = data.get("tool_input", {}) or {}

    # Edit / Write / MultiEdit / NotebookEdit
    path = inp.get("file_path") or inp.get("notebook_path")
    if tool in ("Edit", "Write", "MultiEdit", "NotebookEdit") and path and is_protected_path(path):
        decide("deny", PROTECTED_REASON)

    # Команды терминала
    cmd = inp.get("command")
    if tool in ("Bash", "PowerShell") and cmd:
        if mentions_protected(cmd) and (DELETE_RE.search(cmd) or WRITE_RE.search(cmd)):
            decide("deny", PROTECTED_REASON)
        if DELETE_RE.search(cmd):
            decide("ask", "Команда что-то удаляет. Удаление — только с разрешения пользователя.")

    # Инструменты подключений (Google Диск и т.п.): удаление и перенос в корзину
    if tool.startswith("mcp__") and re.search(r"(delete|trash|clear)", tool, re.IGNORECASE):
        decide("ask", "Действие удаляет данные. Удаление — только с разрешения пользователя.")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        sys.exit(0)
