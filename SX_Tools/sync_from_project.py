"""Копирует рабочие файлы из проекта (2_AutoCAD, 4_Инструкции) в SX_Tools. Запуск: py sync_from_project.py"""
import hashlib
import os
import re
import shutil
import tempfile
from pathlib import Path

here = Path(__file__).resolve().parent
proj = here.parent
src = proj / "2_AutoCAD"
cad = here / "CAD"

lisp = {
    "Однолинейка": ["SX_Schema.dcl", "SX_Set.lsp", "SX_Details.lsp", "SX_Details.dcl"],
    "Компоновка": ["SX_Panel.lsp", "SX_Panel.dcl", "SX_Корпуса.csv"],
    "Длины_трасс": ["DLN.lsp"],
    "Блоки": ["SX_Каталог.lsp", "Каталог_блоков.csv", "Размеры_для_проверки.csv",
              "SX_База_блоков.dwg", "02_Однолинейка.dwg", "SX_Компоновка_пользовательские.dwg"],
}
tools = {"Кабельный_журнал": [("CableJournal_1.4.exe", "CableJournal.exe"), ("КЖ_шаблон.dwg", "КЖ_шаблон.dwg")]}
docs = ["Типовые_узлы.md", "Проверка_компоновки.md", "Программа_SXDRAW.md", "Компоновка_щита.md", "Кабельный_журнал.md", "База_блоков_компоновки.md",
        "Как_заполнять_строки.md", "Категории_режимы_ИБП.md", "Спецификация_и_изменения.md", "Надстройка_на_ленте.md"]

def publish(path, data, expected):
    """Записать готовый файл целиком. При изменении исходного состояния остановиться."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=path.parent) as folder:
        temp = Path(folder) / path.name
        temp.write_bytes(data)
        if (path.read_bytes() if path.exists() else None) != expected:
            raise SystemExit(f"Файл изменился во время обновления: {path}. Повторите сверку.")
        os.replace(temp, path)


def schema_digest(data):
    # Git может развернуть один и тот же LISP с LF или CRLF на другом ПК.
    return hashlib.sha256(data.replace(b"\r\n", b"\n")).hexdigest().encode("ascii")


def schema_version(data, path):
    match = re.search(rb'^\s*\(setq\s+sx:ver\s+"v(\d+)\.(\d+)"\s*\)', data, re.MULTILINE | re.IGNORECASE)
    if not match:
        raise SystemExit(f"Обновление остановлено. Версия sx:ver не найдена: {path}")
    return tuple(map(int, match.groups()))


def sync_schema(source, target):
    stamp = target.with_suffix(".lsp.sha256")
    current = target.read_bytes() if target.exists() else None
    previous = stamp.read_bytes() if stamp.exists() else None
    data = source.read_bytes()
    new_digest = schema_digest(data)
    version = schema_version(data, source)
    if current is not None and current != data:
        digest = schema_digest(current)
        if digest != new_digest and (previous or b"").strip() != digest:
            raise SystemExit(f"Обновление остановлено. В пакете есть несверенная версия:\n{target}\n"
                             f"Сравните её с {source} и перенесите нужные правки в исходник.")
        if version < schema_version(current, target):
            raise SystemExit(f"Обновление остановлено. Версия исходника ниже версии пакета:\n{source}\n{target}")
    if current != data:
        publish(target, data, current)
    if (previous or b"").strip() != new_digest:
        publish(stamp, new_digest + b"\n", previous)
    return int(current != data)


schema = Path("Однолинейка") / "SX_Schema.lsp"
n = sync_schema(src / schema, cad / schema)
if n:
    print("копия:", schema)

def cp(a, b):
    global n
    if not a.exists():
        print("нет файла:", a); return
    b.parent.mkdir(parents=True, exist_ok=True)
    if not b.exists() or a.stat().st_mtime > b.stat().st_mtime or a.stat().st_size != b.stat().st_size:
        shutil.copy2(a, b); n += 1; print("копия:", b.relative_to(here))

for d, files in lisp.items():
    for f in files:
        cp(src / d / f, cad / d / f)
for d, files in tools.items():
    for a, b in files:
        cp(src / d / a, here / "Tools" / b)
for f in docs:
    cp(proj / "4_Инструкции" / f, here / "Docs" / f)
cp(proj / "3_Макросы_Excel/Надстройка/Проектирование.md", here / "Docs/Проектирование.md")
cp(src / "Однолинейка/SX_Схема_3.31.md", here / "Docs/SX_Схема_3.31.md")
guide = (proj / "4_Инструкции/Выпуск_комплекта.md").read_text(encoding="utf-8-sig")
guide = guide.replace("../3_Макросы_Excel/Надстройка/", "").replace("../2_AutoCAD/Однолинейка/", "")
(here / "Docs/Выпуск_комплекта.md").write_text(guide, encoding="utf-8")
print("Обновлено файлов:", n)
