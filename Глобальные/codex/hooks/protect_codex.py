# Обёртка над protect.py для Codex (хук PreToolUse).
# Зачем: Codex не понимает ответ «ask» (считает хук упавшим и выполняет действие)
# и правит файлы через apply_patch, где путь спрятан в тексте патча.
# Что делает:
# - apply_patch: достаёт пути из патча; удаление файла -> запрет; правка исходников -> запрет;
# - остальное проверяет логикой protect.py (сам protect.py не меняется);
# - ответ «ask» заменяет на «deny»: удалять в Codex может только пользователь.
# При ошибке самого хука действие пропускается (как в protect.py), чтобы не ломать работу.
import importlib.util
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))

PATCH_FILE_RE = re.compile(r"^\*\*\* (Add|Update|Delete) File:\s*(.+?)\s*$", re.M)
PATCH_MOVE_RE = re.compile(r"^\*\*\* Move to:\s*(.+?)\s*$", re.M)

DELETE_REASON = ("Удаление запрещено хуком. Не удаляй сам: напиши пользователю, "
                 "что именно нужно удалить, — он удалит сам.")


class Decision(Exception):
    def __init__(self, kind, reason):
        super().__init__(reason)
        self.kind, self.reason = kind, reason


def load_protect():
    spec = importlib.util.spec_from_file_location("protect", os.path.join(HERE, "protect.py"))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)

    def decide(kind, reason):
        raise Decision(kind, reason)

    mod.decide = decide  # перехватываем ответ protect.py вместо печати и выхода
    return mod


def check_patch(protect, patch):
    files = PATCH_FILE_RE.findall(patch)
    paths = [p for _, p in files] + PATCH_MOVE_RE.findall(patch)
    if any(protect.is_protected_path(p) for p in paths):
        raise Decision("deny", protect.PROTECTED_REASON)
    if any(kind == "Delete" for kind, _ in files):
        raise Decision("deny", DELETE_REASON)


def check_other(protect, data):
    """Логика protect.py: подменяем stdin его входными данными."""
    import io
    raw = json.dumps(data, ensure_ascii=False).encode("utf-8")
    old = sys.stdin
    sys.stdin = io.TextIOWrapper(io.BytesIO(raw), encoding="utf-8")
    try:
        protect.main()
    finally:
        sys.stdin = old


def answer(kind, reason):
    if kind == "ask":
        kind, reason = "deny", reason + " " + DELETE_REASON
    if kind != "deny":
        return
    print(json.dumps({"hookSpecificOutput": {
        "hookEventName": "PreToolUse",
        "permissionDecision": "deny",
        "permissionDecisionReason": reason,
    }}, ensure_ascii=True))  # только ASCII: оболочка Windows не испортит кодировку


def main():
    data = json.loads(sys.stdin.buffer.read().decode("utf-8"))
    protect = load_protect()
    tool = data.get("tool_name", "")
    inp = data.get("tool_input", {}) or {}
    try:
        if tool == "apply_patch":
            check_patch(protect, inp.get("command") or inp.get("patch") or inp.get("input") or "")
        else:
            check_other(protect, data)
    except Decision as d:
        answer(d.kind, d.reason)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        main()
    except Exception:
        sys.exit(0)
