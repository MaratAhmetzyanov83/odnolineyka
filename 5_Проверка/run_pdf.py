"""Интеграционный тест PDF и связи с DWG. Нужны Excel, AutoCAD, PyMuPDF и pywin32."""
from pathlib import Path
import tempfile, sys
import win32com.client as win, win32process, time, shutil, fitz
root = Path(__file__).resolve().parents[1]

def main():
    temp = tempfile.TemporaryDirectory(prefix='sx_pdf_', ignore_cleanup_errors=True)
    folder = Path(temp.name)
    print(folder, flush=True)
    shutil.copyfile(root / '2_AutoCAD/Однолинейка/SX_Set.lsp', folder / 'set.lsp')
    old = set(win32process.EnumProcesses())
    cad = win.DispatchEx('AutoCAD.Application')

    def wait(f):
        for i in range(90):
            try:
                return f()
            except Exception:
                if i == 89:
                    raise
                time.sleep(0.5)
    pid = wait(lambda: win32process.GetWindowThreadProcessId(cad.HWND)[1])
    assert pid not in old
    print('AutoCAD', pid, flush=True)
    x = doc = None
    try:
        doc = wait(lambda: cad.Documents.Add())
        time.sleep(2)
        doc.ModelSpace.AddLine(win.VARIANT(8197, [0.0, 0.0, 0.0]), win.VARIANT(8197, [100.0, 50.0, 0.0]))
        for lay in doc.Layouts:
            if not lay.ModelType:
                doc.SetVariable('CTAB', lay.Name)
                doc.PaperSpace.AddText('SX PRINT ' + str(lay.TabOrder), win.VARIANT(8197, [40.0, 50.0, 0.0]), 20.0)
                doc.PaperSpace.AddCircle(win.VARIANT(8197, [60.0, 100.0, 0.0]), 10.0 * lay.TabOrder)
                lay.PlotType = 1
                lay.UseStandardScale = True
                lay.StandardScale = 0
                lay.CenterPlot = True
        doc.SetVariable('CTAB', 'Model' if any((q.Name == 'Model' for q in doc.Layouts)) else next((q.Name for q in doc.Layouts if q.ModelType)))
        doc.SaveAs(str(folder / 'sample.dwg'))
        time.sleep(2)
        x = win.DispatchEx('Excel.Application')
        x.Visible = False
        x.DisplayAlerts = False
        print('Excel', win32process.GetWindowThreadProcessId(x.Hwnd)[1], flush=True)
        path = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else root / '3_Макросы_Excel/Однолинейка.xlam'
        (folder / 'addins').mkdir()
        path = Path(shutil.copyfile(path, folder / 'addins/test.xlam'))
        tpl = Path('2_AutoCAD/Кабельный_журнал/КЖ_шаблон.dwg')
        (folder / tpl).parent.mkdir(parents=True)
        shutil.copyfile(root / tpl, folder / tpl)
        w = x.Workbooks.Open(str(path), 0, True)
        link = path.as_posix().replace('\\', '/').replace('"', '')
        doc.SendCommand(f'(progn (vl-load-com) (vlax-ldata-put "SX_Schema" "xls" "{link}") (vlax-ldata-put "SX_Schema" "panel" "A1") (princ))\n')
        assert x.Run("'" + w.Name + "'!SX_CheckDrawingLink", w, doc) == 'A1'
        print('link OK, layouts', doc.Layouts.Count, flush=True)
        count = x.Run("'" + w.Name + "'!SX_PlotDocument", doc, str(folder))
        assert count == str(doc.Layouts.Count - 1), count
        assert len(list(folder.glob('*.pdf'))) == int(count)
        for f in folder.glob('*.pdf'):
            with fitz.open(stream=f.read_bytes(), filetype='pdf') as pdf:
                print(f.name, len(pdf), pdf[0].rect, len(pdf[0].get_drawings()), pdf[0].get_text(), flush=True)
                assert len(pdf) == 1 and (pdf[0].get_drawings() or pdf[0].get_text())
        print('check no links', flush=True)
        doc.SendCommand('(defun cp:collect-links () nil)\n')
        wait(lambda: doc.SendCommand(f'''(progn (load "{(folder / 'set.lsp').as_posix()}") (sxset:run))\n'''))
        assert 'CPDRAW' in wait(lambda: doc.GetVariable('USERS5'))
        print('PDF OK', flush=True)
        book = folder / 'book.xlsx'
        shutil.copyfile(root / '1_Таблицы_Excel/Однолинейка_тест_сценарии.xlsx', book)
        wb = x.Workbooks.Open(str(book), 0, True)
        x.Run("'" + w.Name + "'!SX_SetQuiet", True)
        review = x.Run("'" + w.Name + "'!SX_KJReview", wb)
        assert "Кабелей в КЖ" in review, review
        print(review, flush=True)
        journal = folder / 'journal.dwg'
        for _ in range(2):
            wb.Activate()
            msg = x.Run("'" + w.Name + "'!SX_KJTo", str(journal), '', cad)
            print(msg, flush=True)
            assert msg.startswith("Кабельный журнал обновлён.") and journal.stat().st_size > 10000
        wb.Close(False)
        print('KJ OK', flush=True)
    finally:
        if x:
            x.Quit()
        if doc:
            doc.Close(False)
        cad.Quit()
        temp.cleanup()
if __name__ == '__main__':
    main()
