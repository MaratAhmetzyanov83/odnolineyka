"""Статическая проверка AutoLISP: скобки, строки, параметры без учёта регистра."""
import sys
import re
from pathlib import Path


def check(path):
    raw = Path(path).read_bytes()
    try:
        code = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        code = raw.decode("cp1251")
    buf, stack, errors = [], [], []
    string = escaped = False
    for num, line in enumerate(code.splitlines(), 1):
        for ch in line:
            if string:
                if escaped:
                    escaped = False
                elif ch == "\\":
                    escaped = True
                elif ch == '"':
                    string = False
                continue
            if ch == ";":
                break
            if ch == '"':
                string = True
                buf.append(" ")
            elif ch == "(":
                stack.append(num)
            elif ch == ")":
                if not stack:
                    errors.append(f"{num}: лишняя )")
                else:
                    stack.pop()
            if not string:
                buf.append(ch)
        buf.append("\n")
        escaped = False
    if string:
        errors.append("незакрытая строка")
    if stack:
        errors.append(f"не закрыты скобки в строках {stack}")
    src = "".join(buf).casefold()
    for match in re.finditer(r"\(\s*defun(?:-q)?\s+([^\s()]+)\s*\(([^()]*)\)", src):
        args = match[2].split()
        for arg in set(args):
            if args.count(arg) > 1 or arg in ("nil", "t"):
                errors.append(f"{match[1]}: повтор или константа {arg}")
    return errors


if __name__ == "__main__":
    failed = False
    for name in sys.argv[1:]:
        problems = check(name)
        print(name, *problems or ["OK"], sep="\n")
        failed |= bool(problems)
    sys.exit(failed or not sys.argv[1:])
