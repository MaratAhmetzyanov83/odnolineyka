"""Проектирование и дополнительные контакты на копиях. Запуск в Windows с Excel и pywin32.

    py 5_Проверка/test_design_excel.py [путь_к_надстройке.xlam]

Проверка открывает только собственный скрытый Excel. Файлы проекта не сохраняются.
"""
from pathlib import Path
import shutil
import sys
import tempfile

ROOT = Path(__file__).resolve().parents[1]
TABLES = ROOT / "1_Таблицы_Excel"
ADDIN = ROOT / "3_Макросы_Excel" / "Однолинейка.xlam"
SCHEME = "Однолинейка"
LOADS = "Нагрузка_щитов"


def verify(app, temp, addin):
    macros = app.Workbooks.Open(str(addin), 0, True)

    def run(name, *args):
        return app.Run("'" + macros.Name + "'!" + name, *args)

    run("SX_SetQuiet", True)
    source = TABLES / "Однолинейка_тест_сценарии.xlsx"
    current = shutil.copyfile(source, temp / "Новая.xlsx")
    previous = shutil.copyfile(source, temp / "Прежняя.xlsx")
    book = app.Workbooks.Open(str(current), 0, False)
    app.Calculate()
    sheet, loads = book.Worksheets(SCHEME), book.Worksheets(LOADS)
    initial = (book.Sheets.Count, book.ProtectStructure, sheet.ProtectContents, loads.ProtectContents)
    assert sheet.Range("A10").Value2 == "ЩТ" and sheet.Range("A55").Value2 == "ЩТ2"
    assert sheet.Range("N25").Value2 == "=" and sheet.Range("O25").Value2 == 2

    def report(mode, *args):
        book.Activate()
        book.Windows(1).Activate()
        assert app.ActiveWorkbook.Name == book.Name, (app.ActiveWorkbook.Name, book.Name)
        result = run("SX_DesignRun", mode, "ЩТ", *args)
        msg = run("SX_GetLastMsg")
        print(mode, result, msg, flush=True)
        assert result >= 0, msg
        out = app.ActiveWorkbook
        assert out.Name != book.Name and out.Sheets.Count == 1
        view = out.Worksheets(1)
        last = view.UsedRange.Row + view.UsedRange.Rows.Count - 1
        data = view.Range(f"B9:H{last}").Value2 if last >= 9 else ()
        assert view.Range("B2").Value2.endswith("ЩТ")
        assert view.Range("B6").Value2 == msg
        assert not data or view.AutoFilterMode
        return out, data, result

    def apply():
        run("SX_ApplyDesign")
        msg = run("SX_GetLastMsg")
        print("  ", msg, flush=True)
        return msg

    # Тестовая книга содержит три щита, общий канал, пропуск, резерв и продолжение кабеля.
    out, rows, n = report("knx")
    assert n == 24
    channels = {row[3]: row for row in rows}
    assert channels[1][0] == "Занят"
    assert channels[2][4] == "24, 25"
    assert channels[3][0] == "Резерв"
    assert channels[4][0] == channels[5][0] == "Свободен"
    assert channels[6][0] == channels[7][0] == "Занят"
    out.Close(False)
    sheet.Range("N27").Value2 = 2
    out, rows, _ = report("knx")
    assert any(r[0] == "Конфликт" and r[3] == 2 for r in rows)
    out.Close(False)
    sheet.Range("N27").Value2 = 25
    out, rows, _ = report("knx")
    assert any(r[0] == "Вне диапазона" for r in rows)
    out.Close(False)
    sheet.Range("N27").Value2 = 6

    book.Activate()
    count = run("SX_ValidatePanel", book, "ЩТ", False)
    assert app.ActiveWorkbook.Name == book.Name
    out, rows, errors = report("check")
    assert errors == count and count > 0
    assert any(r[1] == "AE13" for r in rows)
    assert any(r[1] == "S38" for r in rows)
    assert all(r[5] not in ("ОК", "ok") for r in rows)
    assert all(r[3] != "R.3.01.1" for r in rows)
    out.Close(False)
    assert run("SX_ValidatePanel", book, "нет такого щита", False) == -1

    # Проверяем поиск C+D, сохранение ручной фазы, трехфазных линий и другого щита.
    loads.Range("E4").Value2 = 3
    before = loads.Range("E3:E1000").Value2
    out, rows, n = report("balance")
    assert n > 0 and n == sum(r[0] == "Перенос" for r in rows)
    assert any(r[2] == "Перекос, %" and r[4] > r[5] for r in rows)
    assert loads.Range("E3:E1000").Value2 == before
    assert "Изменено" in apply()
    assert loads.Range("E4").Value2 == 3 and loads.Range("E10").Value2 is None
    assert loads.Range("E3:E1000").Value2 != before
    check = loads.Range("C3:G1000").Value2
    for row in rows:
        if row[0] == "Перенос":
            assert any(r[0] == "ЩТ" and r[1] == row[2] and r[4] == row[5] for r in check)
    assert all(r[2] is None for r in check if r[0] in ("ЩТ2", "ЩС"))
    assert "Восстановлено" in apply()
    assert loads.Range("E3:E1000").Value2 == before
    out.Close(False)
    loads.Range("E4").ClearContents()

    # Отложенная запись, защита от устаревшего плана, повторное применение и возврат.
    original = sheet.Range("I35").Value2
    assert original == "МК-5-1"
    out, rows, n = report("replace", original, "МК-5-2", "I-K")
    assert n == 1 and rows[0][1] == "I35" and sheet.Range("I35").Value2 == original
    sheet.Range("I35").Value2 = "ручная правка"
    assert "изменилась" in apply()
    assert sheet.Range("I35").Value2 == "ручная правка"
    sheet.Range("I35").Value2 = original
    out.Close(False)
    out, rows, n = report("replace", original, "МК-5-2", "I")
    assert "Нет отмеченных" in apply() and sheet.Range("I35").Value2 == original
    out.ActiveSheet.Range("A9").Value2 = "Да"
    assert "Изменено" in apply() and sheet.Range("I35").Value2 == "МК-5-2"
    assert "Восстановлено" in apply() and sheet.Range("I35").Value2 == original
    assert "Изменено" in apply()
    out.Close(False)

    # Закрытая редакция читается без записи. Открытая редакция остаётся у владельца.
    out, rows, n = report("compare", str(previous))
    assert n >= 1 and any(r[4].startswith("I ") and r[5:7] == (original, "МК-5-2") for r in rows)
    out.Close(False)
    assert all(w.Name != previous.name for w in app.Workbooks)
    old = app.Workbooks.Open(str(previous), 0, True)
    assert old.Name == previous.name, (old.Name, previous.name)
    sheet.Range("I35").Value2 = original
    out, rows, n = report("compare", old.Name)
    assert n == 0, rows[:3]
    assert old.Name == previous.name
    out.Close(False)

    # В одной строке схемы есть несколько аппаратов. Сортируем весь отчёт,
    # скрываем отмеченную строку фильтром, затем меняем отметки перед отменой.
    saved = {k: sheet.Range(k).Formula for k in ("I34", "J35", "K35")}
    sheet.Range("I34").Value2 = original
    sheet.Range("J35").Value2 = original
    sheet.Range("K35").Formula = f'="{original}"'
    out, _, n = report("replace", original, "МК-5-2", "I-K")
    assert n == 3
    view = out.Worksheets(1)
    assert view.Buttons("SX_Apply").Caption == "Применить отмеченные"
    table = view.AutoFilter.Range
    assert table.Address == "$A$8:$H$12"
    table.Sort(Key1=view.Range("C9"), Order1=2, Header=1)
    mark = {view.Cells(r, 3).Value2: view.Cells(r, 1) for r in range(9, 13)}
    assert set(mark) == {"I34", "I35", "J35", "K35"}
    mark["K35"].Value2 = "Да"
    assert "пропущена" in apply() and sheet.Range("K35").HasFormula
    mark["K35"].ClearContents()
    mark["I34"].Value2 = mark["J35"].Value2 = "Да"
    table.AutoFilter(Field=3, Criteria1="<>I34")
    assert view.Range("B4").Value2 == "Отмечено видимых: 1 из 3"
    assert "Изменено ячеек — 1" in apply()
    assert [sheet.Range(k).Value2 for k in ("I34", "I35", "J35")] == [original, original, "МК-5-2"]
    view.ShowAllData()
    mark["J35"].ClearContents()
    mark["I35"].Value2 = "Да"
    table.AutoFilter(Field=3, Criteria1="<>J35")
    assert "Восстановлено ячеек — 1" in apply()
    assert all(sheet.Range(k).Value2 == original for k in mark)
    assert "Изменено ячеек — 2" in apply()
    assert [sheet.Range(k).Value2 for k in ("I34", "I35", "J35")] == ["МК-5-2", "МК-5-2", original]
    assert "Восстановлено ячеек — 2" in apply()
    out.Close(False)
    for k, v in saved.items():
        sheet.Range(k).Formula = v
    old.Close(False)
    assert initial == (book.Sheets.Count, book.ProtectStructure, sheet.ProtectContents, loads.ProtectContents)

    # Допконтакт относится к началу группы, даже если выделена вторая линия.
    book.Activate()
    book.Windows(1).Activate()
    book.Protect("sx", True)
    summary = app.Workbooks.Add(-4167)
    run("SX_AuxSummary", book, summary)
    assert summary.Sheets.Count == 1
    book.Activate()

    def add(row, kind, tag, pins, code, mm):
        return run("SX_ContactAddTo", book, row, kind, tag, pins, code, mm)

    assert add(11, "ошибка", "QFD3.1", "13-14", "00100", 8.5) == -1
    assert add(11, "НО", "QFD3.1", "13-14", "00100", 0) == -1
    assert book.Sheets.Count == initial[0]
    assert add(11, "НО", "QFD3.1", "13-14", "00100", 8.5) == 2, run("SX_GetLastMsg")
    assert add(10, "НЗ", "QFD3.2", "21-22", "00201", 6) == 3
    assert add(10, "НО", "QFD3.1", "13-14", "00100", 8.5) == -1
    assert add(8, "Переключающий", "QF1.1", "11-12-14", "00304", 9) == 4
    assert book.ProtectStructure
    contacts = book.Sheets(book.Sheets.Count)
    assert contacts.Name == "Доп_контакты"
    assert contacts.Range("A2:H2").Value2[0] == ("ЩТ", 8, "НО", "QFD3.1", "13-14", "00100", 8.5, "R.1.02.1")
    assert contacts.Range("C2").Validation.Type == 3
    assert contacts.Range("G2").Validation.Type == 2
    sheet.Activate()
    sheet.Range("E10").Select()
    run("SX_AddContact")
    assert app.ActiveSheet.Name == contacts.Name and app.ActiveCell.Address == "$C$2"
    run("SX_AddContact")
    assert app.ActiveSheet.Name == SCHEME and app.ActiveCell.Address == "$E$10"
    contacts.Range("H2").Value2 = "другая линия"
    assert add(10, "НО", "QFD3.3", "31-32", "00004", 9) == -1
    assert contacts.Range("A5").Value2 is None
    contacts.Range("H2").Value2 = "R.1.02.1"
    assert add(10, "НО", "QFD3.3", "31-32", "00100", 8.5) == 5
    assert add(10, "НЗ", "QFD3.4", "34-35", "", "") == 6
    assert "уточните" in run("SX_GetLastMsg")
    assert contacts.Range("F6:G6").Value2[0] == (None, None)
    contacts.Range("A7:H7").Value2 = contacts.Range("A3:H3").Value2
    spec = book.Worksheets("Спецификация")
    if spec.ProtectContents:
        spec.Unprotect("sx")
    for row, code, qty in ((4, "00100", 1), (5, "00100", 1), (6, "00201", 5)):
        spec.Cells(row, 5).Value2 = "'" + code
        spec.Cells(row, 8).Value2 = qty
    run("SX_AuxSummary", book, summary)
    run("SX_AuxSummary", book, summary)
    totals = summary.Worksheets("Допконтакты")
    assert totals.Range("F2").Value2 == "Совпадает" and totals.Range("A6").Value2 is None
    assert totals.Range("E3").Value2 == -4 and "дублей" in totals.Range("F3").Value2
    assert totals.Range("E4").Value2 == 1 and totals.Range("E5").Value2 is None
    assert "ширину" in totals.Range("F5").Value2
    summary.Close(False)
    print("Контакты и защита структуры OK", flush=True)
    book.Close(False)
    assert source.read_bytes() == current.read_bytes() == previous.read_bytes()

    # В штатном шаблоне проверяем разрыв модуля и возобновление номера канала.
    template = TABLES / "Однолинейка_шаблон.xlsx"
    copy = shutil.copyfile(template, temp / "Проверка_каналов.xlsx")
    book = app.Workbooks.Open(str(copy), 0, False)
    sheet = book.Worksheets(SCHEME)
    book.Worksheets("Разбивка_по_щитам").Range("F65:F72").Value2 = "Щ-Тест"
    continued = "MAXIFS" in str(sheet.Range("O70").Formula).upper()
    for cell, value in (("L65", "ZIOMB8V3"), ("N65", "р"), ("N66", 4), ("N67", "+"),
                        ("N68", "'="), ("L69", "-"), ("L70", "R.1" if continued else "-"), ("N70", "р" if continued else ""), ("L71", "-")):
        sheet.Range(cell).Value2 = value
    assert run("SX_DesignRun", "knx", "Щ-Тест") == 8
    assert app.ActiveSheet.Range("F13").Value2 == "67, 68"
    if continued:
        assert app.ActiveSheet.Range("B14").Value2 == "Резерв"
        assert sheet.Range("O70").Value2 == 6
    assert sheet.Range("O71").Value2 in ("", None)
    app.ActiveWorkbook.Close(False)
    book.Close(False)
    assert template.read_bytes() == copy.read_bytes()
    print("Продолжение модуля в шаблоне OK" if continued else "Каналы OK. Шаблон без продолжения модуля.", flush=True)
    macros.Close(False)


def main():
    import win32com.client
    import win32process

    addin = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else ADDIN
    with tempfile.TemporaryDirectory(prefix="sx_design_") as folder:
        temp = Path(folder)
        local = shutil.copyfile(addin, temp / "SX_Design_Test.xlam")
        app = win32com.client.DispatchEx("Excel.Application")
        print("Excel PID", win32process.GetWindowThreadProcessId(app.Hwnd)[1], flush=True)
        try:
            app.Visible = False
            app.DisplayAlerts = False
            app.AskToUpdateLinks = False
            verify(app, temp, local)
        finally:
            for wb in list(app.Workbooks):
                wb.Close(False)
            app.Quit()
    print("SX_Design OK")


if __name__ == "__main__":
    main()
