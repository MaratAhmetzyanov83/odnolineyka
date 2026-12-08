"""Проверка навигации и сводной на копиях в отдельном Excel."""
import sys
import tempfile
import shutil
from pathlib import Path
import win32com.client
import win32process

root = Path(__file__).resolve().parents[1]
def test(addin):
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        paths = [folder / f'{i}.xlsx' for i in [1,2]]
        for path in paths:
            shutil.copyfile(next((root/'1_Таблицы_Excel').glob('*пример*Остров*.xlsx')), path)
        app = win32com.client.DispatchEx('Excel.Application')
        print('Excel',win32process.GetWindowThreadProcessId(app.Hwnd)[1],flush=True)
        app.Visible = False
        app.DisplayAlerts = False
        try:
            macros = app.Workbooks.Open(str(addin),0,True)
            def run(name,*args):
                return app.Run("'"+macros.Name+"'!"+name,*args)
            wb = app.Workbooks.Open(str(paths[0]),0,False)
            n = wb.Sheets.Count
            run('SX_Start')
            run('SX_Start')
            assert wb.Sheets.Count == n+1 and wb.ActiveSheet.Hyperlinks.Count == 9
            print('navigation OK',flush=True)
            sheet = wb.Sheets("Однолинейка")
            sheet.Activate()
            values = sheet.Range("R1:R1000").Value2
            keys = [r[0] for r in values]
            source = [r[0] for r in wb.Sheets("Исходные данные").Range("D1:D1000").Value2]
            n = next(i for i,k in enumerate(keys,1) if i>=3 and k and keys.count(k)==1 and source.count(k)==1)
            sheet.Cells(n,18).Select()
            run("SX_FollowLine")
            assert wb.ActiveSheet.Name == "Исходные данные" and app.ActiveCell.Value2 == keys[n-1]
            run("SX_FollowLine")
            assert wb.ActiveSheet.Name == "Однолинейка" and app.ActiveCell.Row == n
            run("SX_AddNode",1)
            nodes = wb.Sheets("Узлы_схемы")
            assert nodes.Cells(2,3).Value2 == "УЗО" and nodes.Cells(2,8).Value2 == keys[n-1]
            print("line + node OK",flush=True)
            data = wb.Sheets('Спецификация').Range('C4:H160').Value2
            check = sum(r[5] for r in data if isinstance(r[5],(int,float)))
            name = run('SX_SummaryTest','|'.join(map(str,paths)))
            report = app.Workbooks(name)
            total = sum(r[5] for r in report.Worksheets(1).UsedRange.Value2[1:])
            assert abs(total-2*check) < .001,(total,check)
            assert report.Worksheets(2).AutoFilterMode
            print('summary OK',total,flush=True)
            report.Close(False)
            wb.Close(False)
            macros.Close(False)
        finally:
            app.Quit()

if __name__ == '__main__':
    test(Path(sys.argv[1]).resolve() if len(sys.argv)>1 else root/'3_Макросы_Excel/Однолинейка.xlam')
