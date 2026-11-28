# Хук PreToolUse для DeepSeek Harness (через плагин-мост @deepseek-ai/dsh-hooks-codex).
# Мост передаёт только имя инструмента и tool_input.command (для правки файлов — пусто),
# и понимает только запрет. Поэтому:
# - команды терминала (bash, pwsh, exec, …) проверяются логикой protect.py через protect_codex.py;
# - инструменты с именем вида delete/remove — запрет;
# - правку файлов инструментами write/edit отследить нельзя (мост не передаёт путь).
# Запрет: JSON с permissionDecision "deny" в stdout и код выхода 0. Код 2 не годится:
# мост запускает хук через Windows PowerShell, и тот превращает код 2 в 1 (= «пропустить»).
# JSON — только ASCII (кириллица экранирована), чтобы PowerShell не испортил кодировку.
# При ошибке самого хука действие пропускается.
import importlib.util
import json
import pathlib
import re
import sys

# protect.py и protect_codex.py лежат рядом с этим файлом (копии из комплекта)
CODEX_WRAPPER = pathlib.Path(__file__).resolve().parent / "protect_codex.py"
DELETE_TOOL_RE = re.compile(r"(delete|remove|trash|unlink)", re.IGNORECASE)


def load_wrapper():
    spec = importlib.util.spec_from_file_location("protect_codex", CODEX_WRAPPER)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def block(reason):
    sys.stdout.write(json.dumps({"hookSpecificOutput": {
        "hookEventName": "PreToolUse",
        "permissionDecision": "deny",
        "permissionDecisionReason": reason,
    }}, ensure_ascii=True))
    sys.stdout.flush()
    sys.exit(0)


def main():
    data = json.loads(sys.stdin.buffer.read().decode("utf-8"))
    tool = str(data.get("tool_name", ""))
    cmd = (data.get("tool_input") or {}).get("command") or ""
    w = load_wrapper()

    if DELETE_TOOL_RE.search(tool) and not tool.startswith("terminal_"):
        block(w.DELETE_REASON)
    if not cmd:
        return
    protect = w.load_protect()
    try:
        if tool == "apply_patch":
            w.check_patch(protect, cmd)
        else:
            w.check_other(protect, {"tool_name": "Bash", "tool_input": {"command": cmd}})
    except w.Decision as d:
        if d.kind == "ask":
            block(d.reason + " " + w.DELETE_REASON)
        if d.kind == "deny":
            block(d.reason)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        sys.exit(0)
