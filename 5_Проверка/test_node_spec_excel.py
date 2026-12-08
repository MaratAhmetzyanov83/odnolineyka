"""Проверка учёта узлов на копии книги v3.12 в отдельном Excel.

    py 5_Проверка/test_node_spec_excel.py [путь_к_надстройке.xlam]

Проверяет копию указанной или штатной надстройки. Исходная книга остаётся без изменений.
"""
from pathlib import Path
import shutil
import sys
import tempfile

ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "1_Таблицы_Excel" / "Однолинейка_тест_сценарии.xlsx"
ADDIN = ROOT / "3_Макросы_Excel" / "Однолинейка.xlam"


def prepare(book):
    # В копии добавляем свободные места через штатный столбец F. A:C остаются формулами v3.12.
    layout = book.Worksheets("Разбивка_по_щитам")
    ws = book.Worksheets("Однолинейка")
    for sheet in (layout, ws):
        if sheet.ProtectContents:
            sheet.Unprotect("sx")
    layout.Range("F80:F98").Value2 = "ЩУЗ"
    layout.Range("F100:F108").Value2 = "ЩО"
    ws.Range("CP3:CP439").NumberFormat = "@"
    ws.Range("CM3").Formula = '="Подсказка для проектировщика"'
    book.Application.Calculate()
    assert ws.Range("A80:C80").Value2[0] == ("ЩУЗ", 1, 1)
    assert ws.Range("C96").Value2 != ws.Range("C97").Value2
    return ws


def group(ws, start, kind, *items):
    """Тип только в CL первой строки. В каждой позиции CN, CO, CP, CQ, CR."""
    ws.Range(f"CL{start}").Value2 = kind
    ws.Range(f"CN{start}:CR{start + len(items) - 1}").Value2 = tuple(
        (*item, *([None] * (5 - len(item)))) for item in items
    )


def clear_nodes(ws):
    ws.Range("CL3:CL439").ClearContents()
    ws.Range("CN3:CR439").ClearContents()


def kv(ws):
    group(ws, 3, "Ввод KV",
          ("QF-KV1", "C25", "00041"), ("KV1", "< U <", "00017", None, "Исп. 3"))


def ups(ws, start, second="179614"):
    group(ws, start, "ИБП",
          ("QF1", "Т1", "179614"), ("XT1", None, "VPR-4-GY", None, "На ИБП"),
          ("SA1", None, "SW001"), (None, None, "UPS01"),
          ("XT2", None, "VPR-4-GY", None, "От ИБП"), ("QF2", "Т2", second))


def verify(app, temp):
    source = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else ADDIN
    addin = shutil.copyfile(source, temp / "SpecTest.xlam")
    host = app.Workbooks.Open(str(addin), 0, True)

    def run(name, *args):
        return app.Run("'" + host.Name + "'!" + name, *args)

    run("SX_SetQuiet", True)
    target = shutil.copyfile(DEMO, temp / "Узлы.xlsx")
    book = app.Workbooks.Open(str(target), 0, False)
    dst = book.Worksheets("Спецификация")
    protected = dst.ProtectContents

    def snapshot():
        return dst.Range("B4:J160").Value2

    def update(error=None):
        book.Activate()
        book.Windows(1).Activate()
        assert app.ActiveWorkbook.Name == book.Name
        before = snapshot()
        run("SX_UpdateSpec")
        msg = run("SX_GetSpecMsg")
        print(msg.splitlines()[0], error or "OK", flush=True)
        if error is None:
            assert "Обновлено" in msg, msg
        else:
            assert "Не удалось" in msg and error in msg, msg
            assert snapshot() == before
        assert dst.ProtectContents == protected
        return msg

    update()
    baseline = snapshot()
    assert len([item for item in baseline if item[1]]) == 7
    assert baseline[0][3:7] == ("179614", "Chint", "шт.", 6)
    ws = prepare(book)
    kv(ws)
    group(ws, 5, "УЗИП", ("FU1–FU3", "Исп. 1", "FU01"), ("FV1–FV3", "Исп. 2", "FV01"), ())
    group(ws, 80, "Ввод KV", ("QF-KV2", "C16"), ("KV2", "< U <", "00017", None, "Исп. 3"))
    ups(ws, 82)
    group(ws, 88, "УЗИП", ("FU4", "Исп. 1", "FU01", 4), ("FV4", "Исп. 2", "FV01", 1), ())
    msg = update()
    assert "Уточните артикулы" in msg and "Столбец CP, строки 80" in msg, msg
    first = snapshot()

    def check(code, qty):
        matching = [x for x in snapshot() if x[3] == code]
        assert len(matching) == 1 and matching[0][6] == qty, (code, qty, matching)
        return matching[0]

    assert check("179614", 8)[1:6] == baseline[0][1:6]
    assert check("00017", 2)[8] == "Узлы. ЩТ +1, ЩУЗ +1"
    assert check("00041", 1)[1:3] == ("Автоматический выключатель", "C25")
    assert check("FV01", 4)[2] == "Исп. 2"
    assert check("FU01", 7)[2] == "Исп. 1"
    check("SW001", 1)
    check("UPS01", 1)
    check("VPR-4-GY", 2)
    missing = [x for x in first if x[1] and not x[3]]
    assert len(missing) == 1 and missing[0][2] == "C16" and "Уточнить артикул" in missing[0][8]
    assert len({x[0] for x in first if x[0]}) == 15
    update()
    assert snapshot() == first
    run("SX_AcceptChanges")

    def summary():
        report = app.Workbooks(run("SX_SummaryTest", str(target)))
        parts = report.Worksheets("Узлы")
        n = parts.UsedRange.Rows.Count
        assert n == 13, parts.Range(f"A1:I{n}").Value2
        assert parts.Range("H1").Value2 == "Строки листа «Однолинейка»"
        run("SX_NodeSummary", book, report)
        assert parts.UsedRange.Rows.Count == n
        details = {(r[1], r[2] or None): r for r in parts.Range(f"A2:I{n}").Value2}
        total = report.Worksheets("Сводная")
        data = total.Range(f"A2:F{total.UsedRange.Rows.Count}").Value2
        report.Close(False)
        return details, data

    by_panel, products = summary()
    assert by_panel["ЩТ", "FU01"][5] == 3 and by_panel["ЩУЗ", "FU01"][5] == 4
    assert by_panel["ЩТ", "FV01"][7] == "6" and by_panel["ЩУЗ", "FV01"][7] == "89"
    assert by_panel["ЩУЗ", "179614"][5:8] == (2, "QF1, QF2", "82, 87")
    assert by_panel["ЩУЗ", "VPR-4-GY"][5:8] == (2, "XT1, XT2", "83, 86")
    assert by_panel["ЩУЗ", "SW001"][6:8] == ("SA1", "84")
    assert by_panel["ЩУЗ", "UPS01"][6:8] == ("ИБП", "85")
    assert by_panel["ЩТ", "00041"][6:8] == ("QF-KV1", "3")
    assert by_panel["ЩТ", "00017"][4:8] == ("Исп. 3", 1, "KV1", "4")
    assert by_panel["ЩТ", "00017"][8].startswith("Совпадает")
    assert by_panel["ЩУЗ", None][8].startswith("Уточнить артикул")
    assert [r[5] for r in products if r[2] == "179614"] == [8]
    assert [r[5] for r in products if r[2] == "FU01"] == [7]
    ws.Range("CQ88:CQ89").Value2 = 2
    ws.Range("CP80").Value2 = "00042"
    by_panel, _ = summary()
    assert by_panel["ЩТ", "FU01"][8].startswith("Проверьте спецификацию")
    msg = update()
    assert "Уточните артикулы" not in msg and "Добавлено: 1" in msg and "Удалено: 1" in msg, msg
    check("FU01", 5)
    check("FV01", 5)
    check("00042", 1)
    changed = snapshot()
    update()
    assert snapshot() == changed

    # Во второй книге узлы уже заполнены к первому запуску. Сводная по двум книгам.
    other_path = shutil.copyfile(DEMO, temp / "Вторая.xlsx")
    other = app.Workbooks.Open(str(other_path), 0, False)
    other_ws = prepare(other)
    kv(other_ws)
    ups(other_ws, 80, "179616")
    other.Activate()
    other.Windows(1).Activate()
    run("SX_UpdateSpec")
    first_msg = run("SX_GetSpecMsg")
    assert "Это первый запуск" in first_msg, first_msg
    more = other.Worksheets("Спецификация").Range("B4:J160").Value2
    catalog = [r for r in more if r[3] == "179616"]
    assert len(catalog) == 1 and catalog[0][1].startswith("Автоматический выключатель NB1-63")
    assert catalog[0][2:7] == (None, "179616", "Chint", "шт.", 1), catalog
    combined = app.Workbooks(run("SX_SummaryTest", f"{target}|{other_path}"))
    main = combined.Worksheets("Сводная")
    entries = main.Range(f"A2:F{main.UsedRange.Rows.Count}").Value2
    assert [r[5] for r in entries if r[2] == "00017"] == [3]
    assert [r[5] for r in entries if r[2] == "179614"] == [15]
    assert [r[5] for r in entries if r[2] == "VPR-4-GY"] == [4]
    detail = combined.Worksheets("Узлы")
    assert {r[0] for r in detail.Range(f"A2:A{detail.UsedRange.Rows.Count}").Value2} == {book.Name, other.Name}
    combined.Close(False)
    other.Close(False)
    assert DEMO.read_bytes() == other_path.read_bytes()

    # Ошибки разбора должны дойти до пользователя с номером физической строки.
    for cell, value, expected_row in (
        ("CN4", None, 4), ("CL6", "Ввод KV", 6), ("CL8", "УЗИП", 8),
        ("CQ88", 1.5, 88), ("CQ88", 0, 88), ("CQ88", -1, 88),
    ):
        before = ws.Range(cell).Value2
        ws.Range(cell).Value2 = value
        update(f"Однолинейка, строка {expected_row}.")
        ws.Range(cell).Value2 = before
    for start in (96, 98):  # граница страницы, затем граница щита
        group(ws, start, "УЗИП", ("FU",), ("FV",), ())
        update(f"Однолинейка, строка {start + 1}.")
        ws.Range(f"CL{start}").ClearContents()
        ws.Range(f"CN{start}:CN{start + 1}").ClearContents()
    assert snapshot() == changed

    clear_nodes(ws)
    # Резервируем по три места подряд на щит. Получается 160 разных артикулов.
    book.Worksheets("Разбивка_по_щитам").Range("F200:F439").Value2 = tuple(
        (f"Щ{n // 3 + 1}",) for n in range(240)
    )
    ws.Range("CL200:CL439").Value2 = tuple(("УЗИП" if n % 3 == 0 else None,) for n in range(240))
    ws.Range("CN200:CP439").Value2 = tuple(
        (("FU", "FV")[n % 3], None, f"SP-{n}") if n % 3 < 2 else (None, None, None)
        for n in range(240)
    )
    update("Не хватает места")
    clear_nodes(ws)
    book.Worksheets("Разбивка_по_щитам").Range("F200:F439").ClearContents()
    update()
    assert snapshot() == baseline

    # HeatingBOX отражается единожды по существующей модели в L.
    ws.Range("L100").Value2 = "ZCL-8HT230"
    ws.Range("L108").Value2 = "-"
    update()
    check("ZCL-8HT230", 1)
    module_only = snapshot()
    group(ws, 100, "HeatingBOX", (None, None, None, 4, "Кабель 1"), (None, None, None, None, "Кабель 2"))
    update()
    assert snapshot() == module_only
    ws.Range("CQ100").Value2 = 1
    ws.Range("CR100:CR101").ClearContents()
    update()
    assert snapshot() == module_only
    assert ws.Range("CM3").HasFormula
    book.Close(False)
    assert DEMO.read_bytes() == target.read_bytes()
    host.Close(False)


def main():
    import win32com.client
    import win32process

    with tempfile.TemporaryDirectory(prefix="sx_node_spec_") as folder:
        app = win32com.client.DispatchEx("Excel.Application")
        print("Excel PID", win32process.GetWindowThreadProcessId(app.Hwnd)[1], flush=True)
        try:
            app.Visible = False
            app.DisplayAlerts = False
            app.AskToUpdateLinks = False
            verify(app, Path(folder))
        finally:
            for book in list(app.Workbooks):
                book.Close(False)
            app.Quit()
    print("SX_NodeSpec OK")


if __name__ == "__main__":
    main()
