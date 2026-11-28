# Хук PreCompact: перед сжатием контекста сохраняет чекпоинт текущей сессии
# в .claude/checkpoints/<session_id>.md, чтобы после сжатия не терять, где остановились:
# последние 3 запроса пользователя и файлы, изменённые за 24 часа.
# При любой ошибке хук молча завершается и не мешает работе.
import datetime
import json
import os
import pathlib
import re
import sys
import time

HERE = pathlib.Path(__file__).resolve().parent          # <рабочая папка>/.claude/hooks
PROJ = pathlib.Path(os.environ.get("CLAUDE_PROJECT_DIR") or HERE.parent.parent)


def user_messages(transcript_path):
    """Последние 3 сообщения пользователя (только текст, коротко)."""
    msgs = []
    try:
        with open(transcript_path, encoding="utf-8") as f:
            for line in f:
                try:
                    e = json.loads(line)
                except ValueError:
                    continue
                if e.get("type") != "user" or e.get("isMeta") or not e.get("message"):
                    continue
                c = e["message"].get("content")
                if isinstance(c, list):
                    c = " ".join(b.get("text", "") for b in c if isinstance(b, dict) and b.get("type") == "text")
                if not isinstance(c, str):
                    continue
                # убираем служебные вставки и вставленные тексты
                c = re.sub(r"<system-reminder>[\s\S]*?</system-reminder>", "", c)
                c = re.sub(r"<pasted_content[\s\S]*?</pasted_content[^>]*>", "[вставленный текст]", c)
                c = re.sub(r"<[^>]+>", "", c)
                c = re.sub(r"\s+", " ", c).strip()
                if c:
                    msgs.append(c[:300] + ("…" if len(c) > 300 else ""))
    except OSError:
        pass
    return msgs[-3:]


def recent_files(limit=20):
    """Файлы, изменённые за последние 24 часа (без служебной папки .claude)."""
    border = time.time() - 24 * 3600
    found = []
    for root, dirs, files in os.walk(PROJ):
        dirs[:] = [d for d in dirs if d not in (".claude", ".git", "node_modules", "__pycache__")]
        for name in files:
            p = pathlib.Path(root) / name
            try:
                if p.stat().st_mtime >= border:
                    found.append(p.relative_to(PROJ).as_posix())
            except OSError:
                continue
            if len(found) >= limit:
                return found
    return found


def main():
    data = json.loads(sys.stdin.buffer.read().decode("utf-8") or "{}")
    sid = data.get("session_id") or "unknown"
    msgs = user_messages(data.get("transcript_path") or "")
    files = recent_files()
    md = "\n".join([
        "# Чекпоинт сессии", "",
        f"- Время: {datetime.datetime.now():%d.%m.%Y %H:%M}",
        f"- Триггер сжатия: {data.get('trigger', 'unknown')}",
        f"- Сессия: {sid}", "",
        "## Последние запросы пользователя",
        *([f"- {m}" for m in msgs] or ["- (не найдены)"]), "",
        "## Файлы, изменённые за 24 часа",
        *([f"- {f}" for f in files] or ["- (нет)"]), "",
    ])
    out = PROJ / ".claude" / "checkpoints"
    out.mkdir(parents=True, exist_ok=True)
    (out / f"{sid}.md").write_text(md, "utf-8")
    print(f"Checkpoint written to .claude/checkpoints/{sid}.md")


if __name__ == "__main__":
    try:
        main()
    except Exception:
        sys.exit(0)
