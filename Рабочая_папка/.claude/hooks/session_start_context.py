# Хук SessionStart: если сессия продолжается после сжатия контекста или возобновления,
# подставляет её чекпоинт в контекст. Новые сессии и /clear начинаются чисто,
# чтобы не тащить состояние чужой задачи (правило «одна сессия — одна задача»).
# При любой ошибке хук молча завершается и не мешает работе.
import json
import os
import pathlib
import sys

HERE = pathlib.Path(__file__).resolve().parent
PROJ = pathlib.Path(os.environ.get("CLAUDE_PROJECT_DIR") or HERE.parent.parent)


def main():
    data = json.loads(sys.stdin.buffer.read().decode("utf-8") or "{}")
    if data.get("source") not in ("compact", "resume"):
        return
    f = PROJ / ".claude" / "checkpoints" / f"{data.get('session_id', '')}.md"
    if not f.is_file():
        return
    context = (f.read_text("utf-8") +
               "\nЕсли контекст задачи изменился — используй /clear для сброса. "
               "Если задача продолжается — проверь чекпоинт выше.\n")
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"hookSpecificOutput": {
        "hookEventName": "SessionStart", "additionalContext": context}}, ensure_ascii=False))


if __name__ == "__main__":
    try:
        main()
    except Exception:
        sys.exit(0)
