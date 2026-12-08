"""Проверка CL:CR в отдельном Excel. Запускать в Windows с установленным Excel.

    py 5_Проверка/test_row_nodes_excel.py [путь_к_надстройке.xlam]
"""
from hashlib import sha256
from pathlib import Path
import shutil
import sys
import tempfile
import time

ROOT = Path(__file__).resolve().parents[1]
ADDIN = ROOT / "3_Макросы_Excel" / "Однолинейка.xlam"
TEMPLATE = ROOT / "1_Таблицы_Excel" / "Однолинейка_шаблон.xlsx"
SHEET = "Однолинейка"
HEADERS = ("Узел", "Что заполнить", "Обозначение", "Характеристика", "Артикул", "Кол-во", "Подпись")
OPTIONS = (
    "AllowFormattingCells", "AllowFormattingColumns", "AllowFormattingRows",
    "AllowInsertingColumns", "AllowInsertingRows", "AllowInsertingHyperlinks",
    "AllowDeletingColumns", "AllowDeletingRows", "AllowSorting", "AllowFiltering",
    "AllowUsingPivotTables",
)


def protection(sc):
    return (
        sc.ProtectContents, sc.ProtectDrawingObjects, sc.ProtectScenarios, sc.ProtectionMode,
        sc.EnableSelection, sc.EnableAutoFilter, sc.EnableOutlining, sc.EnablePivotTable,
        tuple(getattr(sc.Protection, name) for name in OPTIONS),
    )


def original(sc):
    data = sha256()
    for r in range(1, 1001, 100):
        data.update(repr(sc.Range(f"A{r}:CK{r+99}").Formula).encode())
    return (
        data.hexdigest(), sc.Range("A1:CK1000").Width, sc.Range("A1:CK1000").Height,
        sc.Range("A2").RowHeight, sc.Range("A3").RowHeight, sc.AutoFilter.Range.Address,
        sc.Range("E3").Validation.Formula1, sc.Range("CK3").FormatConditions.Count,
        tuple(sh.Name for sh in sc.Parent.Sheets), sc.Parent.ProtectStructure,
    )


def check(app, folder, path):
    addin = app.Workbooks.Open(str(path), 0, True)
    prefix = f"'{addin.Name}'!"
    app.Run(prefix + "SX_SetQuiet", True)

    def call(method, *args, expected=None):
        state = app.Calculation, app.ScreenUpdating, app.EnableEvents
        start = time.monotonic()
        result = app.Run(prefix + "SX_RowNodes" + method, *args)
        msg = app.Run(prefix + "SX_GetLastMsg")
        print(method, result, round(time.monotonic() - start, 2), msg, flush=True)
        assert state == (app.Calculation, app.ScreenUpdating, app.EnableEvents)
        assert expected is None or result == expected, msg
        return msg

    src = shutil.copyfile(TEMPLATE, folder / "Тест_узлов_в_строках.xlsx")
    book = app.Workbooks.Open(str(src), 0, False)
    sc = book.Worksheets(SHEET)
    sc.Activate()
    sc.Range("E10").Select()
    before = original(sc)
    lock = protection(sc)
    assert lock[0]
    call("Open")
    assert app.ActiveCell.Address == "$CL$10"
    assert app.ActiveWindow.ScrollColumn == 90
    assert lock == protection(sc)
    assert before == original(sc)
    assert sc.Range("CL2:CR2").Value2[0] == HEADERS
    assert sc.Range("CL3").Validation.Type == 3
    assert sc.Range("CL3").Validation.Formula1.replace(";", ",") == "УЗИП,Ввод KV,ИБП,HeatingBOX"
    assert sc.Range("CM3:CM1000").Locked and sc.Range("CM3:CM1000").HasFormula
    assert sc.Range("CQ3:CQ1000").HasFormula and not sc.Range("CQ3:CQ1000").Locked
    assert not sc.Range("CL3:CL1000").Locked and not sc.Range("CN3:CR1000").Locked
    assert sc.Range("CL1000").Validation.Type == 3
    assert sc.Range("CL3").FormatConditions.Count >= 3
    call("Open")
    assert app.ActiveCell.Address == "$A$10" and app.ActiveWindow.ScrollColumn <= 4

    # Роли должны быть видны и до заполнения распределения по щитам.
    for r, kind in ((3, "УЗИП"), (6, "Ввод KV"), (8, "ИБП"), (14, "HeatingBOX")):
        sc.Cells(r, 90).Value2 = kind
    expected = ("FU", "FV", "Резерв", "QF", "KV", "QF", "XT", "байпаса", "имя шины", "XT", "QF", "кабель 1", "кабель 2")
    roles = tuple(row[0] for row in sc.Range("CM3:CM15").Value2)
    print("Роли", roles, flush=True)
    for result, part in zip(roles, expected):
        assert part in result, (result, part)
    assert sc.Range("CQ3:CQ4").Value2 == ((3,), (3,))
    assert sc.Range("CQ14").Value2 == 4
    sc.Range("CQ14").Value2 = 1
    assert sc.Range("CM15").Value2 == ""
    sc.Range("CQ14").Value2 = 4
    sc.Range("CQ4").Value2 = 2
    sc.Range("CN6").Value2 = "QF1"
    sc.Range("CO7").Value2 = "< U <"
    sc.Range("CP6").Value2 = "'000174"
    sc.Range("CR7").Value2 = "Уставка"
    sc.Range("CL9").Value2 = "УЗИП"
    assert sc.Range("CM9").Value2 == "Пересечение узлов"
    sc.Range("CL9").ClearContents()
    assert sc.Range("CM9").Value2 == roles[6]
    sc.Range("CL1000").Value2 = "ИБП"
    assert sc.Range("CM1000").Value2 == "Проверьте место"
    sc.Range("CL1000").ClearContents()
    saved_rows = sc.Range("CL3:CR15").Formula
    call("Prepare", book, expected=1)
    assert saved_rows == sc.Range("CL3:CR15").Formula
    assert before == original(sc) and lock == protection(sc)
    saved = folder / "После_повторного_открытия.xlsx"
    book.SaveCopyAs(str(saved))
    book.Close(False)
    book = app.Workbooks.Open(str(saved), 0, False)
    sc = book.Worksheets(SHEET)
    call("Prepare", book, expected=1)
    assert saved_rows == sc.Range("CL3:CR15").Formula
    assert sc.Range("CP6").Value2 == "000174"
    assert lock == protection(sc)
    book.Close(False)
    assert src.read_bytes() == TEMPLATE.read_bytes()

    # Отдельная книга для проверки занятых ячеек и нестандартных параметров защиты.
    book = app.Workbooks.Add(-4167)
    sc = book.Worksheets(1)
    sc.Name = SHEET
    sc.Range("A2").Value2 = "Щит"
    sc.Range("R2").Value2 = "Линия"
    sc.Range("A3:C20").Value2 = tuple(("Щ1", r, 1) for r in range(1, 19))
    sc.Range("Y3").Value2 = "вручную"
    sc.Range("R8").Value2 = "Занятая линия"
    sc.Range("CP1000").Value2 = "Свои данные"
    assert "другие данные" in call("Prepare", book, expected=-1)
    assert sc.Range("CP1000").Value2 == "Свои данные" and sc.Range("CL2").Value2 is None
    sc.Range("CP1000").ClearContents()
    sc.Range("CR88").Formula = '=""'
    call("Prepare", book, expected=-1)
    assert sc.Range("CR88").HasFormula
    sc.Range("CR88").ClearContents()
    sc.Protect("another", True, True, True)
    call("Prepare", book, expected=-1)
    assert sc.ProtectContents and sc.Range("CL2").Value2 is None
    sc.Unprotect("another")
    sc.Protect("sx", False, True, True, True, True, True, False, False, False, False, False, False, True, True, True)
    sc.EnableSelection = 1
    custom_lock = protection(sc)
    app.Calculation = -4135
    call("Prepare", book, expected=1)
    assert custom_lock == protection(sc), (custom_lock, protection(sc))
    sc.Unprotect("sx")
    sc.Range("CL3").Value2 = "УЗИП"
    sc.Range("CL6").Value2 = "Ввод KV"
    sc.Range("CL8").Value2 = "ИБП"
    sc.Calculate()
    assert sc.Range("Y3").Value2 == "вручную"
    assert sc.Range("CM3:CM13").Value2 == tuple((role,) for role in roles[:11])
    assert sc.Range("CL8").DisplayFormat.Interior.Color != sc.Range("CL3").DisplayFormat.Interior.Color
    sc.Range("C12").Value2 = 2
    sc.Calculate()
    assert sc.Range("CM12").Value2 == "Проверьте место"
    sc.Range("B11").Value2 = 100
    sc.Calculate()
    assert sc.Range("CM11").Value2 == "Проверьте место"
    app.Calculation = -4105
    book.Close(False)
    addin.Close(False)


def main():
    import win32com.client
    import win32process

    path = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else ADDIN
    with tempfile.TemporaryDirectory(prefix="sx_row_nodes_check_") as folder:
        folder = Path(folder)
        local = shutil.copyfile(path, folder / "SX_Rows_Check.xlam")
        app = win32com.client.DispatchEx("Excel.Application")
        print("Excel PID", win32process.GetWindowThreadProcessId(app.Hwnd)[1], flush=True)
        try:
            app.Visible = False
            app.DisplayAlerts = False
            app.AskToUpdateLinks = False
            check(app, folder, local)
        finally:
            for book in list(app.Workbooks):
                book.Close(False)
            app.Quit()
    print("SX_RowNodes OK")


if __name__ == "__main__":
    main()
