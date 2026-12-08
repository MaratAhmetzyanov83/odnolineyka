"""Общие кабели и КЖ. Отдельный Excel, только временная копия v3.12."""
import shutil
import sys
import tempfile
from pathlib import Path
import win32com.client as win

ROOT = Path(__file__).resolve().parents[1]
ADDIN = ROOT / '3_Макросы_Excel/Однолинейка.xlam'


def verify(app, work, addin):
    xlam = app.Workbooks.Open(str(addin), 0, True)

    def run(name, *args):
        return app.Run("'" + xlam.Name + "'!" + name, *args)

    run('SX_SetQuiet', True)
    source = ROOT / '1_Таблицы_Excel/Однолинейка_шаблон.xlsx'
    book = app.Workbooks.Open(str(shutil.copyfile(source, work / 'Example.xlsx')), 0, False)
    app.Calculation = -4135
    lines = book.Worksheets('Исходные данные')
    places = book.Worksheets('Разбивка_по_щитам')
    od = book.Worksheets('Однолинейка')
    for n in range(3, 11):
        mark = f'TE-O.1.{n:02}.1'
        lines.Range(f'C{n}:I{n}').Value2 = (('Привод', mark, .005, 230, 1, 1, 105 if n < 7 else 89),)
        lines.Range(f'L{n}').Value2 = 102 if n < 7 else 86
        lines.Range(f'N{n}:O{n}').Value2 = (('кмс', 14),)
        lines.Range(f'Q{n}:R{n}').Value2 = ((.75, 6),)
        places.Range(f'F{n}').Value2 = 'ЩС'
        places.Range(f'H{n}').Value2 = mark
    od.Range('E3').Value2 = '2P C6A 30мА'
    od.Range('L3').Value2 = 'ZCL-8HT230'
    od.Range('L11').Value2 = '-'
    app.Calculate()
    assert [v[0] for v in od.Range('O3:O10').Value2] == list(range(1, 9))

    def check(count):
        result = run('SX_KJReview', book)
        assert f'Кабелей в КЖ — {count}.' in result, result

    check(2)
    assert run('SX_RowNodesPrepare', book) == 1, run('SX_GetLastMsg')
    od.Range('CL3').Value2 = 'HeatingBOX'
    app.Calculate()
    assert int(od.Range('CQ3').Value2) == 4
    od.Range('CR3').Value2 = 'КГВВнг(А)-LS (14х0,75) L=106-0,11%'
    od.Range('CR4').Value2 = 'КГВВнг(А)-LS (14х0,75) L=90-0,09%'
    check(2)
    od.Range('CQ3').Value2 = 1
    check(8)
    od.Range('CL3').ClearContents()
    od.Range('CQ3:CR4').ClearContents()
    check(2)
    assert app.Calculation == -4135
    book.Close(False)
    xlam.Close(False)


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(prefix='sx_hb_kj_') as folder:
        excel = win.DispatchEx('Excel.Application')
        try:
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.AskToUpdateLinks = False
            verify(excel, Path(folder), Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else ADDIN)
        finally:
            excel.Quit()
    print('HeatingBOX / KJ OK')
