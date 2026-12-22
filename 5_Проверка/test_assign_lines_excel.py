"""DLN_ADD -> разбивка -> однолинейка. Проверка на копии v3.12 в отдельном Excel."""
from pathlib import Path
import shutil
import sys
import tempfile
import zipfile
from xml.etree import ElementTree

import win32com.client


ROOT = Path(__file__).resolve().parents[1]
ADDIN = ROOT / "3_Макросы_Excel/Однолинейка.xlam"
LABEL = "Разнести новые линии по щитам"


def verify(app, work, addin):
    with zipfile.ZipFile(addin) as z:
        xml = ElementTree.fromstring(z.read("customUI/customUI14.xml"))
        button, = xml.findall(".//{*}button[@id='sxAssignNew']")
        assert (button.get("label"), button.get("onAction")) == (LABEL, "SX_OnAction")
    macros = app.Workbooks.Open(str(addin), 0, True)
    run = lambda name, *args: app.Run(f"'{macros.Name}'!{name}", *args)
    run("SX_SetQuiet", True)
    template = ROOT / "1_Таблицы_Excel/Однолинейка_шаблон.xlsx"
    local = work / "Щит.xlsx"
    shutil.copyfile(template, local)
    book = app.Workbooks.Open(str(local), 0, False)
    src, dest, scheme, loads = (book.Worksheets(name) for name in
                                ("Исходные данные", "Разбивка_по_щитам", "Однолинейка", "Нагрузка_щитов"))
    app.Calculation = -4135
    names = ("LED.1", "001", "C.2", "Ручная", "LED.0")
    for row, name in enumerate(names, 21):
        src.Cells(row, 4).Value2 = "'" + name
        if name != "Ручная":
            src.Cells(row, 4).Interior.Color = 13561798
    dest.Range("F21").Value2 = "ЩР"
    dest.Range("H21").Value2 = "LED.0"
    dest.Range("F22").Formula = "=F21"
    dest.Range("H24").Value2 = "Занято"
    before = dest.Range("A3:U24").Formula
    protected = (book.ProtectStructure, dest.ProtectContents, scheme.ProtectContents)

    def place(panel, start, *selection):
        result = run("SX_PlaceNewLines", book, panel, start, *selection)
        print(start, result, run("SX_GetLastMsg"), flush=True)
        return result

    assert place("", 22) == -1
    assert before == dest.Range("A3:U24").Formula
    dest.Range("H24").ClearContents()
    dest.Range("H24").Formula = '=""'
    assert place("ЩР", 22) == -1 and dest.Range("H24").HasFormula
    dest.Range("H24").ClearContents()
    assert place("ЩР", 1000) == -1
    scheme.Range("E23").Value2 = "резерв"
    assert place("ЩР", 22) == -1 and dest.Range("H22").Value2 is None
    scheme.Range("E23").ClearContents()
    dest.Range("F24").Value2 = "ЩС"
    assert place("ЩР", 22) == -1 and dest.Range("H23").Value2 is None
    dest.Range("F24").ClearContents()
    src.Range("D31").Value2 = "С.2"  # кириллица; совпадает с латинской C.2 по правилам DLN
    assert place("ЩР", 22) == -1
    src.Range("D31").ClearContents()
    dest.Range("H25").Value2 = "Старая"
    loads.Range("E4").Value2 = 2
    assert place("ЩР", 22) == -1 and loads.Range("E4").Value2 == 2
    dest.Range("H25").ClearContents()
    loads.Range("E4").ClearContents()
    assert place("", 22, src.Range("D21:D22")) == 2
    assert dest.Range("F22").Formula == "=F21" and dest.Range("F23").Value2 == "ЩР"
    assert dest.Range("H22:H23").Value2 == (("LED.1",), ("001",))
    assert not dest.Range("H23").HasFormula
    assert place("", 24) == 1 and dest.Range("H24").Value2 == "C.2"
    saved = dest.Range("A3:U30").Formula
    assert place("", 25) == 0 and saved == dest.Range("A3:U30").Formula
    assert dest.Range("A3:U21").Formula == before[:19]
    assert protected == (book.ProtectStructure, dest.ProtectContents, scheme.ProtectContents)
    app.Calculation = -4105
    book.Save()
    book.Close(False)
    book = app.Workbooks.Open(str(local), 0, True)
    scheme = book.Worksheets("Однолинейка")
    assert scheme.Range("R21:R24").Value2 == (("LED.0",), ("LED.1",), ("001",), ("C.2",))
    assert scheme.Range("A21:A24").Value2 == (("ЩР",),) * 4
    assert book.Worksheets("Исходные данные").Range("D21:D25").Value2 == tuple((n,) for n in names)
    book.Close(False)
    macros.Close(False)


if __name__ == "__main__":
    addin = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else ADDIN
    with tempfile.TemporaryDirectory() as folder:
        app = win32com.client.DispatchEx("Excel.Application")
        try:
            app.Visible = False
            app.DisplayAlerts = False
            app.AskToUpdateLinks = False
            verify(app, Path(folder), addin)
        finally:
            app.Quit()
    print("SX_AssignNewLines OK")
