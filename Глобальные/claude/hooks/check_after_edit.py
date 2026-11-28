# Хук PostToolUse: проверка синтаксиса сразу после правки файла.
# Идея из claude-code-ultimate-guide (verification-gate): агент, который написал код,
# не должен сам признавать его готовым — проверку делает независимый скрипт.
# - .py            -> компиляция (compile)
# - .js .mjs .cjs  -> node --check
# - .gs            -> копия во временный .js, затем node --check
# - .json          -> разбор json
# - .html          -> встроенные <script> без src (шаблоны Apps Script с <? ?> пропускаются)
# Ошибка -> код 2 и текст в stderr (агент видит его и должен исправить).
# Всё в порядке или хук сам упал -> код 0 и тишина, чтобы не мешать работе.
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

MAX_SIZE = 3 * 1024 * 1024  # большие файлы не проверяем — долго и обычно это данные
SKIP_DIRS = ("node_modules", ".cache", ".git", "__pycache__", "site-packages")
# json с комментариями — не ошибка
JSONC_NAMES = ("tsconfig", "jsconfig", ".eslintrc", "devcontainer")

SCRIPT_RE = re.compile(r"<script\b([^>]*)>(.*?)</script\s*>", re.IGNORECASE | re.DOTALL)
NON_JS_TYPES = ("json", "template", "text/html", "text/x-", "importmap", "babel", "jsx")


def node_check(code, suffix=".js"):
    """Проверяет JS-код через node --check. Возвращает текст ошибки или None."""
    node = shutil.which("node")
    if not node:
        return None
    fd, tmp = tempfile.mkstemp(suffix=suffix)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(code)
        r = subprocess.run([node, "--check", tmp], capture_output=True,
                           text=True, encoding="utf-8", errors="replace", timeout=20)
        if r.returncode != 0:
            # заменяем имя временного файла, чтобы сообщение было понятным
            return (r.stderr or r.stdout).replace(tmp, "<код>").strip()
        return None
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


def line_of(text, pos):
    return text.count("\n", 0, pos) + 1


def check_html(text):
    errors = []
    for m in SCRIPT_RE.finditer(text):
        attrs, code = m.group(1).lower(), m.group(2)
        if "src=" in attrs or not code.strip() or "<?" in code:
            continue
        tm = re.search(r"type\s*=\s*['\"]?([^'\"\s>]+)", attrs)
        stype = tm.group(1) if tm else ""
        if any(t in stype for t in NON_JS_TYPES):
            continue
        suffix = ".mjs" if stype == "module" else ".js"
        # добавляем пустые строки, чтобы номер строки в ошибке совпал с файлом
        start = line_of(text, m.start(2))
        err = node_check("\n" * (start - 1) + code, suffix)
        if err:
            errors.append(f"<script> со строки {start}:\n{err}")
    return "\n\n".join(errors) or None


def check_file(path):
    ext = os.path.splitext(path)[1].lower()
    name = os.path.basename(path).lower()
    if ext == ".py":
        # compile() без записи .pyc: py_compile с cfile=os.devnull падает на Windows
        with open(path, "rb") as f:
            src = f.read()
        try:
            compile(src, path, "exec")
        except SyntaxError as e:
            return f"{e.msg}, строка {e.lineno}: {(e.text or '').strip()}"
        return None
    if ext in (".js", ".mjs", ".cjs", ".gs"):
        with open(path, encoding="utf-8-sig", errors="replace") as f:
            code = f.read()
        return node_check(code, ".mjs" if ext == ".mjs" else ".js")
    if ext == ".json":
        if name.startswith(JSONC_NAMES) or ".vscode" in path.replace("\\", "/").split("/"):
            return None
        with open(path, encoding="utf-8-sig", errors="replace") as f:
            try:
                json.load(f)
            except json.JSONDecodeError as e:
                return f"JSON: {e.msg}, строка {e.lineno}, столбец {e.colno}"
        return None
    if ext in (".html", ".htm"):
        with open(path, encoding="utf-8-sig", errors="replace") as f:
            return check_html(f.read())
    return None


def main():
    try:
        sys.stderr.reconfigure(encoding="utf-8")
        data = json.loads(sys.stdin.buffer.read().decode("utf-8", errors="replace"))
        ti = data.get("tool_input") or {}
        path = ti.get("file_path") or ti.get("notebook_path") or ""
        if not path or not os.path.isfile(path):
            return 0
        parts = path.replace("\\", "/").split("/")
        if any(d in parts for d in SKIP_DIRS) or os.path.getsize(path) > MAX_SIZE:
            return 0
        err = check_file(path)
    except Exception:
        return 0  # сбой самого хука не должен останавливать работу
    if err:
        print(f"Проверка синтаксиса не прошла: {path}\n{err}\n"
              "Найди причину и исправь файл, затем продолжай.", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
