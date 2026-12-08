Attribute VB_Name = "SX_Release"
Option Explicit

Private Const SCHEME As String = "Однолинейка"
Private Const NODES As String = "Узлы_схемы"
Private Const GUIDE As String = "Начать работу"

Private Function Sht(ByVal wb As Workbook, ByVal key As String) As Worksheet
    On Error Resume Next
    Set Sht = wb.Worksheets(key)
End Function

Private Function BookOfPanel() As Workbook
    Dim wb As Workbook
    Set wb = ActiveWorkbook
    If Not wb Is Nothing Then
        If Not Sht(wb, SCHEME) Is Nothing Then Set BookOfPanel = wb: Exit Function
    End If
    Err.Raise 5, , "Сначала откройте книгу щита v3.12."
End Function

Private Sub Heading(ByVal cells As Range)
    With cells
        .Interior.Color = RGB(33, 66, 86)
        .Font.Color = vbWhite
        .Font.Bold = True
        .RowHeight = 26
        .VerticalAlignment = xlCenter
    End With
End Sub

Public Sub SX_Start()
    Dim wb As Workbook, ws As Worksheet, a As Variant, i As Long, r As Long, s As Variant
    On Error GoTo fail
    Set wb = BookOfPanel()
    Set ws = Sht(wb, GUIDE)
    If Not ws Is Nothing Then ws.Activate: Exit Sub
    If wb.ReadOnly Or wb.ProtectStructure Then Err.Raise 5, , "Нужна доступная для записи копия книги."
    Set ws = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    ws.Name = GUIDE
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 31
    ws.Columns("C").ColumnWidth = 76
    ws.Range("B2").Value2 = "Однолинейная схема"
    ws.Range("B2").Font.Size = 16
    ws.Range("B2").Font.Bold = True
    ws.Range("B3").Value2 = "Начать работу"
    ws.Range("C3").Value2 = "Нажмите на название этапа. Синяя ссылка откроет нужную ячейку."
    ws.Range("B5:C5").Value2 = Array("Этап", "Что заполнить или проверить")
    Heading ws.Range("B5:C5")
    a = Array(Array("Исходные данные", "D3", "1. Задать линии", "D — номер линии. E — мощность. I — длина по плану. N — марка кабеля."), _
        Array("Разбивка_по_щитам", "F3", "2. Назначить щит", "F — щит. H — номер линии из исходных данных. Проверьте порядок строк."), _
        Array(SCHEME, "E3", "3. Выбрать аппараты", "E — автомат в первой строке группы. I, J, K — аппараты после автомата."), _
        Array(SCHEME, "L3", "4. Назначить каналы", "L — модель на первой строке. После модуля поставьте минус. N — ручной канал. Результат виден в O."), _
        Array(SCHEME, "R3", "5. Объединить линии", "Выделите соседние строки одного щита. На ленте нажмите «Узел по строкам». Укажите тип и подпись аппарата."), _
        Array(SCHEME, "AE3", "6. Проверить щит", "Выберите строку щита. Нажмите «Проверить щит», затем «Баланс фаз». Перед записью проверьте предложение."), _
        Array("Кабельный_журнал", "P3", "7. Сверить кабели", "Проверьте маркировки. При первом выпуске выберите «КЖ в DWG» и сохраните книгу."), _
        Array("Спецификация", "C4", "8. Проверить состав", "Сверьте ручные позиции. «Сводная» собирает количества из выбранных книг."), _
        Array(SCHEME, "A3", "9. Обновить чертёж", "Сохраните книгу. Откройте общий DWG схемы и компоновки. Нажмите «Обновить комплект»."))
    For i = 0 To UBound(a)
        s = a(i): r = i + 6
        If Not Sht(wb, CStr(s(0))) Is Nothing Then
            ws.Hyperlinks.Add ws.Cells(r, 2), "", "'" & s(0) & "'!" & s(1), , CStr(s(2))
        Else
            ws.Cells(r, 2).Value2 = "Нет листа «" & s(0) & "»"
        End If
        ws.Cells(r, 3).Value2 = s(3)
        If i Mod 2 = 0 Then ws.Range("B" & r & ":C" & r).Interior.Color = RGB(234, 243, 248)
    Next i
    With ws.Range("B6:C14")
        .WrapText = True
        .RowHeight = 46
        .VerticalAlignment = xlCenter
    End With
    ws.Range("B18").Value2 = "К линии"
    ws.Range("C18").Value2 = "Выберите строку. Кнопка переключает схему и исходные данные по номеру линии."
    ws.Range("B19").Value2 = "Доп. контакт"
    ws.Range("C19").Value2 = "Выберите строку автомата или дифавтомата. Укажите тип, обозначение, выводы и ширину."
    ws.Range("B18:C19").WrapText = True
    ws.Range("B18:C19").RowHeight = 38
    ws.Range("B16").Value2 = "Возврат к инструкции"
    ws.Range("C16").Value2 = "На любом листе нажмите «Начать работу» на ленте «Однолинейка»."
    ws.Range("C16").WrapText = True
    ws.Rows(16).RowHeight = 34
    ActiveWindow.DisplayGridlines = False
    Exit Sub
fail:
    MsgBox Err.Description, vbExclamation, GUIDE
End Sub

Public Sub SX_AddNode(Optional ByVal preset As Long = 0)
    Dim wb As Workbook, ws As Worksheet, src As Worksheet, sel As Range, c As Range
    Dim p As String, lines As String, k As String, r As Long, i As Long, kind As Variant, ids As Object, tag As String
    On Error GoTo fail
    Set wb = BookOfPanel()
    Set src = wb.Worksheets(SCHEME)
    If wb.ReadOnly Then Err.Raise 5, , "Сохраните доступную для записи копию книги."
    If ActiveSheet.Name <> SCHEME Or TypeName(Selection) <> "Range" Then GoTo help
    Set sel = Intersect(Selection.EntireRow, src.Range("R3:R1000"))
    If sel Is Nothing Then GoTo help
    If sel.Areas.Count <> 1 Then GoTo help
    Set ids = CreateObject("Scripting.Dictionary")
    ids.CompareMode = vbTextCompare
    For Each c In sel
        k = Trim$(CStr(c.Value2))
        If k <> "" Then
            If p = "" Then p = Trim$(CStr(src.Cells(c.Row, 1).Value2))
            If p = "" Or p <> Trim$(CStr(src.Cells(c.Row, 1).Value2)) Then GoTo help
            If Not ids.Exists(k) Then
                ids.Add k, True
                If Len(lines) Then lines = lines & "; "
                lines = lines & k
            End If
        End If
    Next c
    If lines = "" Then GoTo help
    kind = preset
    If preset = 0 Then kind = Application.InputBox(p & "   Линий " & ids.Count & vbLf & "1 — УЗО      2 — АВДТ      3 — Автомат      4 — Рубильник", "Аппарат узла", 1, Type:=1)
    If VarType(kind) = vbBoolean Then Exit Sub
    If kind < 1 Or kind > 4 Or kind <> Fix(kind) Then Err.Raise 5, , "Выберите аппарат от 1 до 4."
    Set ws = Sht(wb, NODES)
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        ws.Name = NODES
        ws.Range("A1:H1").Value2 = Array("Щит", "ID узла", "Аппарат", "Обозначение", "Подпись аппарата", "ID родителя", "Фаз", "Линии из R")
        Heading ws.Range("A1:H1")
        ws.Columns("A:G").ColumnWidth = 17
        ws.Columns("E").ColumnWidth = 28
        ws.Columns("H").ColumnWidth = 46
        ws.Range("A2:H1000").NumberFormat = "@"
        ws.Range("C2:C1000").Validation.Add xlValidateList, , , "УЗО,АВДТ,Автомат,Рубильник"
        ws.Range("G2:G1000").Validation.Add xlValidateList, , , "1,3"
        ws.Range("J1").Value2 = "Вложенные аппараты"
        ws.Columns("J").ColumnWidth = 42
        ws.Range("J2").Value2 = "Укажите в F код родителя из B."
        ws.Range("J3").Value2 = "У родителя можно оставить H пустым."
        ws.Range("J4").Value2 = "Сохраните книгу перед SXUPDATE."
    End If
    If ws.Range("A1").Value2 <> "Щит" Or ws.Range("B1").Value2 <> "ID узла" Then Err.Raise 5, , "Проверьте заголовки существующего листа «Узлы_схемы»."
    r = 2
    For i = 1 To 8
        r = Application.Max(r, ws.Cells(ws.Rows.Count, i).End(xlUp).Row + 1)
    Next i
    If Len(lines) > 32767 Then Err.Raise 5, , "Слишком много номеров. Разделите группу."
    If r > 1000 Then Err.Raise 5, , "Нет свободной строки для узла."
    i = 1
    Do
        tag = "U" & i: i = i + 1
    Loop While Application.CountIf(ws.Range("B2:B1000"), tag) > 0
    ws.Cells(r, 1).Resize(1, 8).Value2 = Array(p, tag, Choose(kind, "УЗО", "АВДТ", "Автомат", "Рубильник"), "", "", "", "", lines)
    ws.Range("D" & r & ":G" & r).Interior.Color = RGB(255, 242, 197)
    ws.Cells(r, 8).WrapText = True
    ws.Rows(r).AutoFit
    Application.Goto ws.Cells(r, 4), False
    Exit Sub
help:
    MsgBox "На листе «Однолинейка» выделите соседние строки одного щита с номерами линий в R.", vbInformation
    Exit Sub
fail:
    MsgBox Err.Description, vbExclamation, "Узел по строкам"
End Sub

Public Sub SX_Summary()
    Dim dlg As Object, files As New Collection, item As Variant
    Set dlg = Application.FileDialog(msoFileDialogFilePicker)
    dlg.Title = "Выберите книги щитов. Для нескольких файлов удерживайте Ctrl."
    dlg.Filters.Clear
    dlg.Filters.Add "Книги щитов", "*.xlsx"
    dlg.AllowMultiSelect = True
    If dlg.Show <> -1 Then Exit Sub
    For Each item In dlg.SelectedItems
        files.Add item
    Next item
    On Error GoTo fail
    MakeSummary files
    Exit Sub
fail:
    MsgBox Err.Description, vbExclamation, "Сводная спецификация"
End Sub

Public Function SX_SummaryTest(ByVal paths As String) As String
    Dim files As New Collection, v As Variant
    For Each v In Split(paths, "|")
        files.Add v
    Next v
    MakeSummary files
    SX_SummaryTest = ActiveWorkbook.Name
End Function

Private Sub MakeSummary(ByVal files As Collection)
    Dim totals As Object, paths As Object, src As Workbook, wb As Workbook, own As Boolean, candidate As Workbook
    Dim d As Worksheet, ws As Worksheet, sh As Worksheet, r As Long, j As Long, n As Long
    Dim a As Variant, f As Variant, key As String, qty As Variant, row As Variant, k As Variant, info As String, last As Long
    Dim oldEvents As Boolean, oldScreen As Boolean, data As Collection, v As Variant, before As Long
    oldEvents = Application.EnableEvents: oldScreen = Application.ScreenUpdating
    On Error GoTo fail
    Application.EnableEvents = False: Application.ScreenUpdating = False
    Set totals = CreateObject("Scripting.Dictionary")
    Set paths = CreateObject("Scripting.Dictionary")
    Set data = New Collection
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1): ws.Name = "Сводная"
    Set d = wb.Worksheets.Add(After:=ws): d.Name = "По книгам"
    For Each f In files
        If LCase$(Right$(f, 5)) <> ".xlsx" Then Err.Raise 5, , "Нужен формат XLSX."
        If paths.Exists(LCase$(f)) Then Err.Raise 5, , "Повтор книги " & f
        paths.Add LCase$(f), True
        Set src = Nothing: own = False
        For Each candidate In Application.Workbooks
            If StrComp(candidate.FullName, f, vbTextCompare) = 0 Then Set src = candidate: Exit For
        Next candidate
        If src Is Nothing Then
            Set src = Workbooks.Open(CStr(f), UpdateLinks:=0, ReadOnly:=True, AddToMru:=False, IgnoreReadOnlyRecommended:=True)
            own = True
        End If
        Set sh = Sht(src, "Спецификация")
        If sh Is Nothing Then Err.Raise 5, , "Нет листа «Спецификация»."
        last = Application.Max(160, sh.Cells(sh.Rows.Count, 8).End(xlUp).Row)
        If last > 50000 Then Err.Raise 5, , "Проверьте границы спецификации."
        a = sh.Range("C1:H" & last).Value2
        before = data.Count
        For r = 4 To last
            qty = a(r, 6)
            If IsError(qty) Then Err.Raise 5, , "Ошибка количества H" & r
            If Len(Trim$(CStr(qty))) = 0 Then
                If Len(Trim$(CStr(a(r, 3)))) > 0 Then Err.Raise 5, , "Нет количества H" & r
                GoTo skipRow
            End If
            If Not IsNumeric(qty) Then Err.Raise 5, , "Проверьте количество H" & r
            If CDbl(qty) = 0 Then GoTo skipRow
            If Trim$(CStr(a(r, 1))) = "" Then Err.Raise 5, , "Нет наименования C" & r
            key = ""
            For j = 1 To 5
                key = key & ChrW(31) & LCase$(Application.Trim(CStr(a(r, j))))
            Next j
            If Not totals.Exists(key) Then totals.Add key, Array(a(r, 1), a(r, 2), a(r, 3), a(r, 4), a(r, 5), 0#)
            row = totals(key): row(5) = row(5) + CDbl(qty): totals(key) = row
            data.Add Array(src.Name, r, a(r, 1), a(r, 2), a(r, 3), a(r, 4), a(r, 5), CDbl(qty))
skipRow:
        Next r
        If before = data.Count Then Err.Raise 5, , "Нет позиций с количеством."
        SX_AuxSummary src, wb
        SX_NodeSummary src, wb
        If own Then src.Close False
        own = False
    Next f
    ws.Range("A1:F1").Value2 = Array("Наименование", "Марка", "Артикул", "Изготовитель", "Ед.", "Количество")
    d.Range("A1:H1").Value2 = Array("Книга", "Строка", "Наименование", "Марка", "Артикул", "Изготовитель", "Ед.", "Количество")
    ws.Range("A2:E" & totals.Count + 1).NumberFormat = "@"
    d.Range("A2:G" & data.Count + 1).NumberFormat = "@"
    n = 1
    For Each k In totals.Keys
        n = n + 1
        ws.Cells(n, 1).Resize(1, 6).Value2 = totals(k)
    Next k
    n = 1
    For Each v In data
        n = n + 1
        d.Cells(n, 1).Resize(1, 8).Value2 = v
    Next v
    wb.Activate
    For Each sh In wb.Worksheets
        sh.Activate
        With sh.UsedRange
            Heading .Rows(1)
            .AutoFilter
            .Columns.AutoFit
            For j = 1 To .Columns.Count
                .Columns(j).ColumnWidth = Application.Min(62, .Columns(j).ColumnWidth + 3)
            Next j
            .WrapText = True
            .Rows.AutoFit
        End With
        If Application.Visible And Not ActiveWindow Is Nothing Then
            ActiveWindow.SplitRow = 1
            ActiveWindow.FreezePanes = True
        End If
    Next sh
    ws.Activate
finish:
    Application.ScreenUpdating = oldScreen: Application.EnableEvents = oldEvents
    On Error GoTo 0
    If info <> "" Then Err.Raise 5, , info
    Exit Sub
fail:
    info = CStr(f) & vbLf & Err.Description & " (" & Erl & ")"
    On Error Resume Next
    If own Then src.Close False
    If Not wb Is Nothing Then wb.Close False
    GoTo finish
End Sub

Private Function CADDocument(ByRef app As Object) As Object
    On Error Resume Next
    Set app = GetObject(, "AutoCAD.Application")
    Set CADDocument = app.ActiveDocument
    On Error GoTo 0
    If CADDocument Is Nothing Then Err.Raise 5, , "Откройте в AutoCAD общий DWG схемы и компоновки."
    If app.ActiveDocument.GetVariable("CMDACTIVE") <> 0 Then Err.Raise 5, , "Завершите команду в AutoCAD."
End Function

Private Function LinkedJournal(ByVal wb As Workbook) As String
    Dim s As String, fs As Object
    On Error Resume Next
    s = wb.Names("SX_KJ_DWG").RefersTo
    On Error GoTo 0
    If Left$(s, 2) <> "=""" Then Err.Raise 5, , "Сначала укажите отдельный чертёж кнопкой «КЖ в DWG». Затем сохраните книгу."
    s = Mid$(s, 3, Len(s) - 3)
    If InStr(s, ":") = 0 And Left$(s, 2) <> "\\" Then s = wb.Path & "\" & s
    Set fs = CreateObject("Scripting.FileSystemObject")
    s = fs.GetAbsolutePathName(s)
    If Not fs.FileExists(s) Or LCase$(Right$(s, 4)) <> ".dwg" Then Err.Raise 5, , "Проверьте привязку КЖ. Нет файла " & s
    LinkedJournal = s
End Function

Private Function CadCall(ByVal doc As Object, ByVal command As String) As String
    Dim orig As String, result As String, msg As String
    orig = doc.GetVariable("USERS5")
    On Error GoTo fail
    doc.SetVariable "USERS5", "SX_WAIT"
    doc.SendCommand command & vbCr
    result = doc.GetVariable("USERS5")
    If result = "SX_WAIT" Or result = "" Then Err.Raise 5, , "Нет ответа от AutoCAD. Проверьте SX Tools и выполните SXTRELOAD."
    CadCall = result
finish:
    doc.SetVariable "USERS5", orig
    On Error GoTo 0
    If msg <> "" Then Err.Raise 5, , msg
    Exit Function
fail:
    msg = Err.Description
    Resume finish
End Function

Public Function SX_CheckDrawingLink(ByVal wb As Workbook, ByVal doc As Object) As String
    Dim book As String
    If Len(wb.FullName) > 250 Then Err.Raise 5, , "Слишком длинный путь книги для проверки связи с AutoCAD."
    book = CadCall(doc, "(progn (setvar ""USERS5"" (cond ((vlax-ldata-get ""SX_Schema"" ""xls"")) (T ""?""))) (princ))")
    If StrComp(Replace(book, "/", "\"), wb.FullName, vbTextCompare) <> 0 Then Err.Raise 5, , "Активный чертёж связан с другой книгой или ещё не привязан. Проверьте SXDRAW." & vbLf & book
    SX_CheckDrawingLink = CadCall(doc, "(progn (setvar ""USERS5"" (cond ((vlax-ldata-get ""SX_Schema"" ""panel"")) (T ""?""))) (princ))")
End Function

Public Sub SX_UpdateSet()
    Dim wb As Workbook, app As Object, doc As Object, kj As String, p As String, res As String, cnt As Long
    Dim stage As String, oldQuiet As Boolean, d As Object, msg As String, backup As String, fs As Object
    oldQuiet = SX_Quiet
    On Error GoTo fail
    Set wb = BookOfPanel()
    If Not wb.Saved Or wb.Path = "" Then Err.Raise 5, , "Сохраните изменения книги перед обновлением."
    Set doc = CADDocument(app)
    If doc.ReadOnly Or doc.Path = "" Or Not doc.Saved Then Err.Raise 5, , "Сохраните общий DWG и проверьте доступ на запись."
    kj = LinkedJournal(wb)
    For Each d In app.Documents
        If StrComp(d.FullName, kj, vbTextCompare) = 0 Then Err.Raise 5, , "Закройте отдельный DWG кабельного журнала перед обновлением."
    Next d
    p = SX_CheckDrawingLink(wb, doc)
    cnt = SX_ValidatePanel(wb, p, False)
    If cnt < 0 Then Err.Raise 5, , "Не удалось проверить щит. " & SX_LastMsg
    If cnt > 0 Then
        cnt = SX_ValidatePanel(wb, p, True)
        Exit Sub
    End If
    msg = SX_KJReview(wb)
    If MsgBox("Обновить щит «" & p & "»?" & vbLf & SX_LastMsg & vbLf & msg & vbLf & doc.FullName & vbLf & "Все привязанные компоновки в этом DWG и отдельный КЖ" & vbLf & kj & vbLf & "Чертежи будут сохранены.", vbYesNo + vbQuestion + vbDefaultButton2, "Обновить комплект") <> vbYes Then Exit Sub
    Set fs = CreateObject("Scripting.FileSystemObject")
    backup = Environ$("LOCALAPPDATA") & "\SX_Резерв_" & Format(Now, "yyyymmdd_hhnnss")
    fs.CreateFolder backup
    fs.CopyFile doc.FullName, backup & "\Щит.dwg", False
    fs.CopyFile kj, backup & "\КЖ.dwg", False
    stage = "Проверьте схему и компоновку в AutoCAD. Изменения в DWG могли остаться несохранёнными."
    res = CadCall(doc, "(progn (sxset:run) (princ))")
    If Left$(res, 3) <> "OK " Then Err.Raise 5, , res
    stage = "Схема и компоновка обновлены в памяти. Не удалось сохранить DWG."
    doc.Save
    stage = "Общий DWG сохранён. Проверьте КЖ."
    SX_SetQuiet True
    wb.Activate
    SX_LastMsg = ""
    msg = SX_KJTo(kj, , app)
    SX_SetQuiet oldQuiet
    If InStr(msg, "Кабельный журнал обновлён.") <> 1 Then Err.Raise 5, , msg
    MsgBox "Схема обновлена. Компоновок обновлено — " & Mid$(res, 4) & "." & vbLf & msg & vbLf & "Резерв " & backup, vbInformation, "Выпуск"
    Exit Sub
fail:
    msg = Err.Description
    SX_SetQuiet oldQuiet
    MsgBox stage & vbLf & msg & vbLf & backup, vbExclamation, "Выпуск остановлен"
End Sub

Private Sub PlotSheets(ByVal doc As Object, ByVal path As String, ByRef count As Long)
    Dim layout As Object, prev As Object, i As Long, bg As Variant, target As String, msg As String, before As Long
    Dim fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    before = count
    Set prev = doc.ActiveLayout
    bg = doc.GetVariable("BACKGROUNDPLOT")
    On Error GoTo fail
    doc.SetVariable "BACKGROUNDPLOT", 0
    For i = 1 To doc.Layouts.Count - 1
        For Each layout In doc.Layouts
            If Not layout.ModelType And layout.TabOrder = i Then
                doc.SetVariable "CTAB", CStr(layout.Name)
                target = path & "\" & Format$(count + 1, "000") & "_" & fs.GetBaseName(doc.Name) & ".pdf"
                Application.StatusBar = "Печать " & doc.Name & "   " & layout.Name
                If fs.FileExists(target) Then Err.Raise 5, , "Файл уже существует."
                If Not doc.Plot.PlotToFile(target, "DWG To PDF.pc3") Then Err.Raise 5, , "Ошибка печати " & layout.Name
                If Not fs.FileExists(target) Then Err.Raise 5, , "Не создан файл " & target
                If fs.GetFile(target).Size < 100 Then Err.Raise 5, , "Пустой файл " & target
                count = count + 1
                Exit For
            End If
        Next layout
    Next i
    If count = before Then Err.Raise 5, , "В DWG нет листов для печати."
finish:
    On Error Resume Next
    doc.SetVariable "CTAB", CStr(prev.Name)
    doc.SetVariable "BACKGROUNDPLOT", bg
    On Error GoTo 0
    If msg <> "" Then Err.Raise 5, , msg
    Exit Sub
fail:
    msg = doc.Name & " (" & Erl & ") " & Err.Description
    Resume finish
End Sub

Public Sub SX_SetPDF()
    Dim app As Object, doc As Object, wb As Workbook, kj As String, dlg As Object, folder As String
    Dim journal As Object, own As Boolean, d As Object, n As Long, msg As String, p As String
    On Error GoTo fail
    Set wb = BookOfPanel()
    Set doc = CADDocument(app)
    p = SX_CheckDrawingLink(wb, doc)
    kj = LinkedJournal(wb)
    If StrComp(doc.FullName, kj, vbTextCompare) = 0 Then Err.Raise 5, , "Нужен отдельный DWG кабельного журнала."
    Set dlg = Application.FileDialog(msoFileDialogFolderPicker)
    dlg.Title = "Папка для PDF всех листов щита «" & p & "» и КЖ"
    If dlg.Show <> -1 Then Exit Sub
    folder = dlg.SelectedItems(1) & "\PDF_" & Format$(Now, "yyyymmdd_hhnnss")
    MkDir folder
    PlotSheets doc, folder, n
    For Each d In app.Documents
        If StrComp(d.FullName, kj, vbTextCompare) = 0 Then Set journal = d: Exit For
    Next d
    If journal Is Nothing Then
        Set journal = app.Documents.Open(kj, True)
        own = True
    End If
    journal.Activate
    PlotSheets journal, folder, n
    msg = "Создано PDF по листам — " & n & "."
finish:
    On Error Resume Next
    If own Then journal.Close False
    doc.Activate
    Application.StatusBar = False
    MsgBox msg & vbLf & folder, vbInformation, "Комплект PDF"
    Exit Sub
fail:
    msg = "Печать остановлена. Готово листов — " & n & "." & vbLf & Err.Description
    Resume finish
End Sub

' Проверка отдельного экземпляра AutoCAD без обращения к открытому у проектировщика.
Public Function SX_PlotDocument(ByVal doc As Object, ByVal folder As String) As String
    Dim count As Long
    On Error GoTo failed
    PlotSheets doc, folder, count
    SX_PlotDocument = CStr(count)
    Exit Function
failed:
    SX_PlotDocument = "!" & Err.Description
End Function
Public Sub SX_FollowLine()
    Dim wb As Workbook, src As Worksheet, dst As Worksheet, key As String, a As Variant
    Dim i As Long, hit As Long, col As String, row As Long
    On Error GoTo fail
    Set wb = BookOfPanel()
    Set src = wb.ActiveSheet
    row = ActiveCell.Row
    If row < 3 Or row > 1000 Then GoTo help
    Select Case src.Name
        Case SCHEME
            key = Trim$(CStr(src.Cells(row, 18).Value2))
            Set dst = wb.Worksheets("Исходные данные")
            col = "D"
        Case "Исходные данные", "Разбивка_по_щитам"
            key = Trim$(CStr(src.Cells(row, IIf(src.Name = "Исходные данные", 4, 8)).Value2))
            Set dst = wb.Worksheets(SCHEME)
            col = "R"
        Case Else
            GoTo help
    End Select
    If Len(key) = 0 Then GoTo help
    a = dst.Range(col & "1:" & col & "1000").Value2
    For i = 3 To UBound(a)
        If Not IsError(a(i, 1)) Then
            If StrComp(Trim$(CStr(a(i, 1))), key, vbTextCompare) = 0 Then
                If hit <> 0 Then Err.Raise 5, , "Линия «" & key & "» встречается несколько раз на листе «" & dst.Name & "». Проверьте строки " & hit & " и " & i & "."
                hit = i
            End If
        End If
    Next i
    If hit = 0 Then Err.Raise 5, , "Номер «" & key & "» отсутствует на листе «" & dst.Name & "»."
    Application.Goto dst.Cells(hit, IIf(col = "R", 5, 4)), True
    Exit Sub
help:
    MsgBox "Выберите строку с номером линии на листе «Однолинейка», «Исходные данные» или «Разбивка_по_щитам».", vbInformation
    Exit Sub
fail:
    MsgBox Err.Description, vbExclamation, "К линии"
End Sub
