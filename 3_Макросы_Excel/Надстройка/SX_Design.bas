Attribute VB_Name = "SX_Design"
' Проектирование в v3.12. Отчёт живёт в отдельной книге. Исходная книга остаётся открытой.
Option Explicit
Option Compare Text

Private Const SCHEME As String = "Однолинейка"
Private Const LOADS As String = "Нагрузка_щитов"
Private Const SOURCE As String = "Исходные данные"
Private Const DISTR As String = "Разбивка_по_щитам"
Private Const LASTROW As Long = 1000
Private Const HEADER As Long = 8
Private Const CONTACTS As String = "Доп_контакты"

' Сохраняем только последний план. Из ячеек отчёта данные в проект не переносятся.
Private mBook As Workbook, mView As Worksheet, mPlan As Collection
Private mBefore As Variant, mLoads As Variant, mPreview As Variant
Private mPanel As String, mDevicePlan As Boolean, mWritten As Collection

Private Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    Dict.CompareMode = vbTextCompare
End Function

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
End Function

Private Function Letter(ByVal c As Long) As String
    If c > 26 Then Letter = Chr$(64 + (c - 1) \ 26)
    Letter = Letter & Chr$(65 + (c - 1) Mod 26)
End Function

Private Sub Fail(ByVal message As String)
    Err.Raise vbObjectError + 312, "Проектирование", message
End Sub

Private Sub Warn(ByVal message As String)
    SX_LastMsg = message
    If Not SX_Quiet Then MsgBox message, vbExclamation, "Однолинейка"
End Sub

Private Function ReadScheme(ByVal wb As Workbook) As Variant
    Dim ws As Worksheet, a As Variant
    If wb Is Nothing Then Fail "Откройте книгу щита v3.12."
    On Error Resume Next
    Set ws = wb.Worksheets(SCHEME)
    On Error GoTo 0
    If ws Is Nothing Then Fail "Выберите книгу с листом «Однолинейка»."
    If Application.Calculation = xlCalculationManual Then
        wb.Worksheets(SOURCE).Calculate
        wb.Worksheets(DISTR).Calculate
        wb.Worksheets(LOADS).Calculate
        wb.Worksheets(DISTR).Calculate
        ws.Calculate
    End If
    a = ws.Range("A1:CK" & LASTROW).Value2
    If Txt(a(2, 1)) <> "Щит" Or Txt(a(2, 18)) <> "Линия" Or Txt(a(2, 22)) <> "Фаза" Then _
        Fail "Проверьте шапку A, R и V на листе «Однолинейка». Нужна таблица v3.12."
    ReadScheme = a
End Function

Private Function ChoosePanel(ByVal wb As Workbook, Optional ByVal allowFirst As Boolean = False) As String
    Dim panels As Object, a As Variant, r As Long, p As String, hint As String, names As Variant
    Set panels = Dict()
    a = ReadScheme(wb)
    For r = 3 To LASTROW
        p = Txt(a(r, 1))
        If Len(p) > 0 Then panels(p) = p
    Next r
    If panels.Count = 0 And allowFirst Then
        ChoosePanel = Trim$(InputBox("В разбивке пока нет щитов. Введите имя первого щита.", "Разнести новые линии"))
        Exit Function
    End If
    If panels.Count = 0 Then Fail "Сначала укажите щит в столбце F листа «Разбивка_по_щитам»."
    names = panels.Keys
    hint = names(0)
    If panels.Count = 1 Then
        ChoosePanel = hint
        Exit Function
    End If
    If ActiveSheet.Name = SCHEME Then
        r = ActiveCell.Row
        If r >= 3 And r <= LASTROW Then
            If panels.Exists(Txt(a(r, 1))) Then hint = Txt(a(r, 1))
        End If
    End If
    If SX_Quiet Then
        p = hint
    Else
        p = Trim$(InputBox("Укажите щит из списка." & vbCrLf & Left$(Join(names, ", "), 800), "Выбор щита", hint))
    End If
    If p = "" Then Exit Function
    If Not panels.Exists(p) Then Fail "Щит «" & p & "» не найден в столбце A."
    ChoosePanel = panels(p)
End Function

Private Function LineKey(ByVal raw As Variant) As String
    ' Те же похожие буквы, что в dl:norm. В H переносится исходное написание.
    Dim key As String, i As Long
    key = UCase$(Txt(raw))
    For i = 1 To Len("АВЕКМНОРСТХУ")
        key = Replace(key, Mid$("АВЕКМНОРСТХУ", i, 1), Mid$("ABEKMHOPCTXY", i, 1))
    Next i
    LineKey = key
End Function

Private Function NewMarks(ByVal src As Worksheet, ByVal dest As Worksheet, ByVal picked As Range) As Collection
    Dim used As Object, counts As Object, marks As New Collection
    Dim inputs As Variant, assigned As Variant, key As String, r As Long, cell As Range, eligible As Boolean
    Set used = Dict()
    Set counts = Dict()
    inputs = src.Range("D1:D" & LASTROW).Value2
    assigned = dest.Range("H1:H" & LASTROW).Value2
    For r = 3 To LASTROW
        key = LineKey(inputs(r, 1))
        If key <> "" Then counts(key) = CLng(counts(key)) + 1
        key = LineKey(assigned(r, 1))
        If key <> "" Then used(key) = True
    Next r
    For r = 21 To LASTROW
        key = LineKey(inputs(r, 1))
        If key <> "" And Not used.Exists(key) Then
            Set cell = src.Cells(r, 4)
            eligible = True
            If Not picked Is Nothing Then eligible = Not Intersect(picked, cell) Is Nothing And Not cell.EntireRow.Hidden
            If eligible And cell.Interior.Color = RGB(198, 239, 206) Then
                If counts(key) > 1 Then Fail "Повтор марки «" & inputs(r, 1) & "» в исходных данных, D" & r & "."
                marks.Add CStr(inputs(r, 1))
            End If
        End If
    Next r
    Set NewMarks = marks
End Function

Private Function HasConstants(ByVal area As Range) As Boolean
    Dim found As Range
    On Error Resume Next
    Set found = area.SpecialCells(xlCellTypeConstants)
    On Error GoTo 0
    HasConstants = Not found Is Nothing
End Function

Private Sub CheckPlaces(ByVal ws As Worksheet, ByVal panel As String, ByVal first As Long, ByVal qty As Long)
    Dim sc As Worksheet, loads As Worksheet, r As Long, last As Long, f As Range, h As Range
    Dim extended As Boolean, nextLoad As Long, lastLoad As Long, span As Long
    Set sc = ws.Parent.Worksheets(SCHEME)
    Set loads = ws.Parent.Worksheets("Нагрузка_щитов")
    If first < 3 Or first > LASTROW - qty + 1 Then Fail "Нужны свободные места подряд в строках 3–1000."
    last = first + qty - 1
    For r = Application.Max(3, first - 5) To last
        Select Case Txt(sc.Cells(r, 90).Value2)
            Case "ИБП", "UPS": span = 6
            Case "УЗИП", "SPD": span = 3
            Case "Ввод KV", "KV": span = 2
            Case Else: span = 0
        End Select
        If span > 0 And r + span > first Then Fail "Место занято узлом схемы из CL" & r & "."
    Next r
    For r = first To last
        Set f = ws.Cells(r, 6)
        Set h = ws.Cells(r, 8)
        If h.EntireRow.Hidden Then Fail "Строка " & r & " скрыта. Проверьте диапазон в разбивке."
        If h.MergeCells Or f.MergeCells Or Application.CountA(ws.Range("G" & r & ":H" & r)) > 0 Or _
           Application.CountA(ws.Cells(r, 15)) > 0 Then Fail "Строка " & r & " в разбивке занята. Выберите другое место."
        If Not IsEmpty(f.Value2) Or f.HasFormula Then
            If Txt(f.Value2) <> panel Then Fail "F" & r & " занята. Выбран щит «" & panel & "»."
        Else
            extended = True
            If ws.ProtectContents And f.Locked Then Fail "Защищена ячейка F" & r & "."
        End If
        If ws.ProtectContents And h.Locked Then Fail "Защищена ячейка H" & r & "."
        If HasConstants(sc.Range("A" & r & ":CR" & r)) Or _
           Application.CountA(sc.Range("D" & r & ":F" & r), sc.Range("I" & r & ":L" & r), sc.Cells(r, 14), sc.Cells(r, 25)) > 0 Then _
            Fail "В строке " & r & " однолинейки уже есть ручные данные. Выберите другое место."
    Next r
    If extended And last < LASTROW Then
        Dim names As Variant
        names = ws.Range("F1:F" & LASTROW).Value2
        For r = last + 1 To LASTROW
            If Txt(names(r, 1)) = panel Then Fail "Изменятся номера мест щита ниже строки " & last & ". Выберите готовые места щита или его конец."
        Next r
    End If
    ' Нагрузка_щитов собирает H без пропусков. Фаза в E и ручные значения привязаны к строке.
    Dim lines As Variant
    lines = ws.Range("H1:H" & LASTROW).Value2
    nextLoad = 3
    lastLoad = 2 + qty
    For r = 3 To LASTROW
        If Txt(lines(r, 1)) <> "" Then
            lastLoad = lastLoad + 1
            If r < first Then nextLoad = nextLoad + 1
        End If
    Next r
    If HasConstants(loads.Range("A" & nextLoad & ":L" & lastLoad)) Or _
       Application.CountA(loads.Range("E" & nextLoad & ":E" & lastLoad)) > 0 Then _
        Fail "На листе «Нагрузка_щитов» есть ручные назначения в строках " & nextLoad & "–" & lastLoad & ". Выберите место после этих линий."
End Sub

Public Sub SX_AssignNewLines()
    Dim picked As Range, wb As Workbook, n As Long
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If ActiveSheet.Name = SOURCE And TypeName(Selection) = "Range" Then
        If Selection.Columns.Count = 1 And Selection.Column = 4 Then Set picked = Selection
    End If
    n = SX_PlaceNewLines(wb, "", 0, picked)
End Sub

Public Function SX_PlaceNewLines(ByVal wb As Workbook, ByVal panel As String, ByVal first As Long, Optional ByVal picked As Range) As Long
    Dim src As Worksheet, ws As Worksheet, marks As Collection, filled As New Collection, cell As Range
    Dim r As Long, i As Long, hint As Long, preview As String, msg As String, target As Range
    Dim vals() As Variant, events As Boolean, writing As Boolean, startedH As Boolean, calc As Long
    On Error GoTo problem
    Set src = wb.Worksheets(SOURCE)
    Set ws = wb.Worksheets(DISTR)
    If wb.ReadOnly Then Fail "Книга открыта только для чтения."
    If Txt(src.Range("D2").Value2) <> "Номер линии" Or Txt(ws.Range("F2").Value2) <> "Щит" Or _
       Txt(ws.Range("H2").Value2) <> "Номер линии" Then Fail "Проверьте заголовки разбивки и исходных данных v3.12."
    If Not picked Is Nothing Then
        If Not picked.Parent Is src Then Fail "Выберите марки в исходных данных этой книги."
    End If
    Set marks = NewMarks(src, ws, picked)
    If marks.Count = 0 Then
        msg = "Новых зелёных марок для переноса нет."
        GoTo finished
    End If
    If panel = "" Then panel = ChoosePanel(wb, True)
    If panel = "" Then Exit Function
    If first = 0 Then
        hint = Application.Max(3, ws.Cells(LASTROW + 1, 8).End(xlUp).Row + 1)
        If ActiveSheet Is ws Then
            If ActiveCell.Column = 8 And ActiveCell.Row >= 3 Then hint = ActiveCell.Row
        End If
        Application.Goto ws.Cells(Application.Min(hint, LASTROW), 8), True
        On Error Resume Next
        Set cell = Application.InputBox("Щит «" & panel & "». Линий к переносу: " & marks.Count & "." & vbCrLf & _
            "Выберите первую свободную ячейку H в разбивке.", "Разнести новые линии", ActiveCell.Address, Type:=8)
        On Error GoTo problem
        If cell Is Nothing Then Exit Function
        If Not cell.Parent Is ws Then Fail "Выберите место на листе «" & DISTR & "» этой книги."
        If cell.CountLarge <> 1 Or cell.Column <> 8 Then Fail "Выберите одну ячейку в столбце H."
        first = cell.Row
    End If
    CheckPlaces ws, panel, first, marks.Count
    Set target = ws.Cells(first, 8).Resize(marks.Count)
    For i = 1 To Application.Min(8, marks.Count)
        preview = preview & vbCrLf & "H" & first + i - 1 & "   " & marks(i)
    Next i
    If marks.Count > 8 Then preview = preview & vbCrLf & "… ещё " & marks.Count - 8
    msg = "Щит «" & panel & "», " & target.Address(False, False) & ". Линий: " & marks.Count & "."
    If Not SX_Quiet Then
        If MsgBox(msg & preview & vbCrLf & "Записать в разбивку?", vbYesNo + vbQuestion + vbDefaultButton2, "Разнести новые линии") <> vbYes Then Exit Function
    End If
    ReDim vals(1 To marks.Count, 1 To 1)
    For i = 1 To marks.Count
        vals(i, 1) = "'" & marks(i)
    Next i
    events = Application.EnableEvents
    calc = Application.Calculation
    Application.EnableEvents = False
    writing = True
    If marks.Count > 1 Then Application.Calculation = xlCalculationManual
    For r = first To first + marks.Count - 1
        Set cell = ws.Cells(r, 6)
        If IsEmpty(cell.Value2) Then
            filled.Add cell
            cell.Value2 = "'" & panel
        End If
    Next r
    startedH = True
    target.Value2 = vals
    For i = 1 To marks.Count
        If StrComp(CStr(target.Cells(i).Value2), marks(i), vbBinaryCompare) <> 0 Then Fail "Excel изменил марку из строки " & first + i - 1 & "."
    Next i
    If Application.Calculation <> calc Then Application.Calculation = calc
    Application.EnableEvents = events
    writing = False
    SX_PlaceNewLines = marks.Count
    msg = "Записано. " & msg
finished:
    SX_LastMsg = msg
    If Not SX_Quiet Then MsgBox msg, vbInformation, "Разнести новые линии"
    Exit Function
problem:
    msg = Err.Description
    If writing Then
        On Error Resume Next
        If startedH Then target.ClearContents
        For Each cell In filled
            cell.ClearContents
        Next cell
        If Application.Calculation <> calc Then Application.Calculation = calc
        Application.EnableEvents = events
    End If
    SX_PlaceNewLines = -1
    Warn msg
End Function

Public Sub SX_BalancePhases()
    StartTask "balance"
End Sub

Public Sub SX_CheckPanel()
    StartTask "check"
End Sub

Public Sub SX_KNXChannels()
    StartTask "knx"
End Sub

Public Sub SX_ReplaceDevices()
    StartTask "replace"
End Sub

Public Sub SX_ComparePanels()
    StartTask "compare"
End Sub

Private Sub StartTask(ByVal mode As String)
    Dim book As Workbook, p As String, f As String, fromText As String, toText As String
    Dim path As Variant, c As Long, n As Long
    On Error GoTo problem
    Set book = ActiveWorkbook
    p = ChoosePanel(book)
    If p = "" Then Exit Sub
    If mode = "replace" Then
        If SX_Quiet Then Fail "Укажите поле и значения через SX_DesignRun."
        f = "I-K"
        If ActiveSheet.Name = SCHEME Then
            c = ActiveCell.Column
            If c = 5 Or c = 8 Or (c >= 9 And c <= 12) Then
                f = Letter(c)
                If ActiveCell.Row >= 3 Then fromText = Txt(ActiveCell.Value2)
            End If
        End If
        f = UCase$(Trim$(InputBox("E — ручной автомат. H — автомат по результату подбора (запись в E)." & vbCrLf & _
            "I-K — все аппараты. I, J или K — один столбец. L — модель модуля.", "Где заменить", f)))
        If f = "" Then Exit Sub
        fromText = Trim$(InputBox("Укажите старое значение целиком. Щит «" & p & "».", "Что заменить", fromText))
        If fromText = "" Then Exit Sub
        toText = Trim$(InputBox("Укажите новое значение. Проверьте перечень перед записью.", "На что заменить"))
        If toText = "" Then Exit Sub
    ElseIf mode = "compare" Then
        If SX_Quiet Then Fail "Передайте имя предыдущей редакции через SX_DesignRun."
        path = Application.GetOpenFilename("Книга Excel (*.xlsx),*.xlsx", , "Предыдущая редакция щита «" & p & "»")
        If VarType(path) = vbBoolean Then Exit Sub
        fromText = CStr(path)
    End If
    n = SX_DesignRun(mode, p, fromText, toText, f)
    Exit Sub
problem:
    Warn Err.Description
End Sub

' Для вызова из VBA. True показывает отчёт, False только возвращает число ошибок.
Public Function SX_ValidatePanel(ByVal wb As Workbook, ByVal panel As String, Optional ByVal showReport As Boolean = True) As Long
    Dim a As Variant
    On Error GoTo problem
    a = ReadScheme(wb)
    SX_ValidatePanel = CheckData(wb, a, panel, showReport)
    Exit Function
problem:
    SX_ValidatePanel = -1
    SX_LastMsg = Err.Description
    If showReport Then Warn SX_LastMsg
End Function

' Программный запуск для проверок. Вход — активная книга, выход — отдельная книга.
Public Function SX_DesignRun(ByVal mode As String, ByVal panel As String, Optional ByVal oldValue As String = "", _
        Optional ByVal newValue As String = "", Optional ByVal colId As String = "") As Long
    Dim wb As Workbook, a As Variant, r As Long, screen As Boolean
    screen = Application.ScreenUpdating
    On Error GoTo problem
    Set wb = ActiveWorkbook
    Application.ScreenUpdating = False
    a = ReadScheme(wb)
    For r = 3 To LASTROW
        If Txt(a(r, 1)) = panel Then Exit For
    Next r
    If r > LASTROW Or Len(panel) = 0 Then Fail "Щит «" & panel & "» не найден."
    Select Case mode
        Case "balance": SX_DesignRun = Balance(wb, a, panel)
        Case "knx": SX_DesignRun = ChannelReport(wb, a, panel)
        Case "check": SX_DesignRun = CheckData(wb, a, panel, True)
        Case "replace": SX_DesignRun = DevicePlan(wb, a, panel, colId, Trim$(oldValue), Trim$(newValue))
        Case "compare": SX_DesignRun = CompareBook(wb, a, panel, oldValue)
        Case Else: Fail "Неизвестный режим проектирования."
    End Select
    Application.ScreenUpdating = screen
    Exit Function
problem:
    SX_DesignRun = -1
    SX_LastMsg = Err.Description
    Application.ScreenUpdating = screen
    Warn SX_LastMsg
End Function

' Общий вид отчётов. Передаём снимки значений, включая строки со знаком "=".
Private Function Report(ByVal wb As Workbook, ByVal p As String, ByVal title As String, ByVal summary As String, _
        ByVal detail As String, ByVal heads As Variant, ByVal widths As Variant, ByVal items As Collection) As Worksheet
    Dim ws As Worksheet, resultBook As Workbook, n As Long, i As Long, j As Long, cols As Long
    Dim v As Variant, body() As Variant, block As Range, cell As Range, rowLabel As Variant
    Set resultBook = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = resultBook.Worksheets(1)
    ws.Name = title
    cols = UBound(heads) + 1
    n = items.Count
    With ws.Range("B2").Resize(HEADER + n - 1, cols)
        .Font.Name = "Calibri"
        .Font.Size = 10
        .Font.Color = RGB(35, 59, 80)
        .VerticalAlignment = xlCenter
        .RowHeight = 16
    End With
    ws.Columns("A").ColumnWidth = 2
    For j = 0 To cols - 1
        ws.Columns(2 + j).ColumnWidth = widths(j)
    Next j
    With ws.Range("B2").Resize(1, cols)
        .Rows.RowHeight = 25
        .Font.Size = 14
        .Font.Bold = True
        .Borders(xlEdgeBottom).Color = RGB(157, 184, 201)
    End With
    ws.Range("B2").Value2 = title & "   " & p
    ws.Range("B3").Value2 = title
    ws.Range("B3").Font.Color = RGB(81, 107, 125)
    ws.Range("B5").Value2 = "Книга «" & wb.Name & "». Снимок от " & Format$(Now, "dd.mm.yyyy hh:nn")
    ws.Range("B6").Value2 = summary
    ws.Range("B6").Font.Bold = True
    ws.Range("B7").Value2 = detail
    ws.Range("B7").Font.Italic = True
    With ws.Cells(HEADER, 2).Resize(1, cols)
        .Value2 = heads
        .Interior.Color = RGB(35, 59, 80)
        .Font.Bold = True
        .Font.Color = vbWhite
        .HorizontalAlignment = xlCenter
        .RowHeight = 24
    End With
    If n > 0 Then
        ReDim body(1 To n, 1 To cols)
        For i = 1 To n
            v = items(i)
            For j = 0 To UBound(v)
                If VarType(v(j)) = vbString Then
                    If Len(v(j)) > 0 Then body(i, j + 1) = "'" & Left$(v(j), 32766)
                Else
                    body(i, j + 1) = v(j)
                End If
            Next j
        Next i
        Set block = ws.Cells(HEADER + 1, 2).Resize(n, cols)
        block.Value2 = body
        Select Case title
            Case "Каналы KNX": block.Columns(4).HorizontalAlignment = xlCenter
            Case "Проверка щита", "Замена аппаратов": block.Columns(3).HorizontalAlignment = xlCenter
            Case "Баланс фаз": block.Columns(5).Resize(n, 2).HorizontalAlignment = xlCenter
            Case "Сравнение редакций": block.Columns(3).Resize(n, 2).HorizontalAlignment = xlCenter
        End Select
        block.WrapText = True
        block.Rows.AutoFit
        ws.Cells(HEADER, 2).Resize(n + 1, cols).AutoFilter
        Set cell = block.Columns(1)
        For Each rowLabel In Array("Ошибка", "Конфликт", "Вне диапазона", "Удалена", "Проверить", "Резерв", "Свободен", "Добавлена", "Перенос", "Итог")
            With cell.FormatConditions.Add(xlCellValue, xlEqual, "=""" & rowLabel & """")
                Select Case rowLabel
                    Case "Ошибка", "Конфликт", "Вне диапазона", "Удалена": .Interior.Color = RGB(255, 215, 210)
                    Case "Проверить", "Резерв": .Interior.Color = RGB(255, 235, 181)
                    Case "Свободен", "Добавлена": .Interior.Color = RGB(202, 238, 221)
                    Case Else: .Interior.Color = RGB(208, 230, 245)
                End Select
            End With
        Next rowLabel
    End If
    ActiveWindow.DisplayGridlines = False
    If Application.Visible Then
        With ActiveWindow
            .SplitRow = HEADER
            .SplitColumn = 0
            .FreezePanes = True
        End With
    End If
    ' Печать возможна и без настроенного принтера при следующем открытии.
    On Error Resume Next
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$1:$" & HEADER
    End With
    On Error GoTo 0
    SX_LastMsg = summary
    Set Report = ws
End Function

Private Function SameRow(ByRef a As Variant, ByVal i As Long, ByRef b As Variant, ByVal k As Long) As Boolean
    Dim j As Long
    For j = 1 To UBound(a, 2)
        If VarType(a(i, j)) <> VarType(b(k, j)) Then Exit Function
        If StrComp(CStr(a(i, j)), CStr(b(k, j)), vbBinaryCompare) <> 0 Then Exit Function
    Next j
    SameRow = True
End Function

Private Function EqualGrid(ByRef a As Variant, ByRef b As Variant) As Boolean
    Dim i As Long
    If UBound(a, 1) <> UBound(b, 1) Or UBound(a, 2) <> UBound(b, 2) Then Exit Function
    For i = 1 To UBound(a, 1)
        If Not SameRow(a, i, b, i) Then Exit Function
    Next i
    EqualGrid = True
End Function

Private Sub RememberState()
    mBefore = mBook.Worksheets(SCHEME).Range("A1:CK" & LASTROW).Value2
    mLoads = mBook.Worksheets(LOADS).Range("C1:G" & LASTROW).Value2
End Sub

Private Sub AttachPlan(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal p As String, ByVal edits As Collection, _
                       Optional ByVal devices As Boolean = False)
    Dim button As Object, n As Long, marks As Range
    If edits.Count = 0 Then Exit Sub
    If wb.ReadOnly Then
        ws.Range("B7").Value2 = "Книга открыта только для чтения. Запись недоступна."
        Exit Sub
    End If
    Set mBook = wb
    Set mView = ws
    Set mPlan = edits
    mPanel = p
    mDevicePlan = devices
    Set mWritten = Nothing
    n = ws.AutoFilter.Range.Rows.Count - 1
    mPreview = ws.Range("B9").Resize(n, 7).Value2
    Set button = ws.Buttons.Add(ws.Range("G2").Left, ws.Range("G2").Top + 1, 125, 22)
    button.Name = "SX_Apply"
    button.Caption = "Применить (" & edits.Count & ")"
    button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!SX_ApplyDesign"
    If devices Then
        button.Width = 158
        button.Caption = "Применить отмеченные"
        ws.AutoFilterMode = False
        ws.Columns("A").ColumnWidth = 14
        With ws.Cells(HEADER, 1)
            .Value2 = "Отметка"
            .Interior.Color = ws.Cells(HEADER, 2).Interior.Color
            .Font.Color = vbWhite
            .Font.Bold = True
        End With
        Set marks = ws.Range("A9").Resize(n)
        marks.HorizontalAlignment = xlCenter
        marks.Interior.Color = RGB(235, 245, 253)
        marks.Validation.Add xlValidateList, xlValidAlertStop, , "Да"
        marks.Validation.ErrorMessage = "Выберите «Да» или очистите отметку."
        marks.Validation.ShowError = True
        With marks.FormatConditions.Add(xlExpression, , "=$B9=""Пропуск""")
            .Interior.Color = RGB(229, 229, 229)
        End With
        ws.Range("A8").Resize(n + 1, 8).AutoFilter
        ws.Range("B4").Formula = "=""Отмечено видимых: ""&SUBTOTAL(103," & marks.Address & ")&"" из " & edits.Count & """"
    End If
    RememberState
End Sub

Private Function MarkedDevices(ByRef grid As Variant, ByVal undoing As Boolean) As Collection
    Dim original As Object, batch As New Collection, i As Long, addr As String, cell As Range
    Set original = Dict()
    For i = 1 To UBound(mPreview, 1)
        original.Add CStr(mPreview(i, 2)), i
    Next i
    If Application.CountA(mView.Range("C9:C" & mView.Rows.Count)) <> original.Count Then Fail "Список замен изменён. Повторите предпросмотр."
    For i = 1 To UBound(grid, 1)
        addr = Txt(grid(i, 2))
        If Not original.Exists(addr) Then Fail "Адрес в отчёте изменён или повторяется. Повторите предпросмотр."
        If Not SameRow(grid, i, mPreview, CLng(original(addr))) Then Fail "Отчёт изменён. Повторите предпросмотр."
        original.Remove addr
        Set cell = mView.Cells(HEADER + i, 1)
        If Not undoing And Not cell.EntireRow.Hidden Then
            If Not IsEmpty(cell.Value2) Then
                If cell.HasFormula Or Txt(cell.Value2) <> "Да" Then Fail "В " & cell.Address(False, False) & " выберите «Да» или очистите отметку."
                If grid(i, 1) <> "Замена" Then Fail "Ячейка " & addr & " пропущена. Снимите отметку."
                batch.Add mPlan(addr)
            End If
        End If
    Next i
    If undoing Then
        Set MarkedDevices = mWritten
    Else
        If batch.Count = 0 Then Fail "Нет отмеченных видимых замен. Выберите «Да» в столбце «Отметка»."
        Set MarkedDevices = batch
    End If
End Function

Private Sub PutValue(ByVal target As Range, ByVal v As Variant)
    If IsEmpty(v) Then
        target.ClearContents
    ElseIf VarType(v) = vbString Then
        target.Value2 = "'" & v
    Else
        target.Value2 = v
    End If
End Sub

Public Sub SX_ApplyDesign()
    Dim wb As Workbook, found As Boolean, a As Variant, edit As Variant, target As Range
    Dim screen As Boolean, events As Boolean, completed As Long, i As Long, dest As Long, src As Long
    Dim question As String, message As String, rollbackFailed As Boolean, viewGrid As Variant, calc As Long
    Dim batch As Collection, undoing As Boolean
    events = Application.EnableEvents
    screen = Application.ScreenUpdating
    calc = Application.Calculation
    On Error GoTo problem
    If mView Is Nothing Then Fail "Сформируйте предпросмотр заново."
    If Not ActiveSheet Is mView Then Fail "Используйте последний предпросмотр или сформируйте его заново."
    For Each wb In Application.Workbooks
        If wb Is mBook Then found = True
    Next wb
    If Not found Then Fail "Исходная книга закрыта. Откройте её и повторите предпросмотр."
    If mBook.ReadOnly Then Fail "Книга открыта только для чтения."
    a = ReadScheme(mBook)
    If Not EqualGrid(a, mBefore) Then Fail "Схема изменилась. Повторите предпросмотр."
    a = mBook.Worksheets(LOADS).Range("C1:G" & LASTROW).Value2
    If Not EqualGrid(a, mLoads) Then Fail "Нагрузки изменились. Повторите предпросмотр."
    viewGrid = mView.Range("B9").Resize(UBound(mPreview, 1), UBound(mPreview, 2)).Value2
    undoing = Not mWritten Is Nothing
    If mDevicePlan Then
        Set batch = MarkedDevices(viewGrid, undoing)
    Else
        If Not EqualGrid(viewGrid, mPreview) Then Fail "Отчёт изменён. Повторите предпросмотр."
        Set batch = mPlan
    End If
    src = 3
    dest = 4
    question = "Применить"
    If undoing Then
        src = 4
        dest = 3
        question = "Отменить"
    End If
    For Each edit In batch
        Set target = mBook.Worksheets(edit(0)).Cells(edit(1), edit(2))
        If target.HasFormula Or target.MergeCells Then Fail "В ячейке " & target.Address & " формула или объединение."
        If target.Parent.ProtectContents And target.Locked Then Fail "Ячейка " & target.Address & " защищена."
        If StrComp(CStr(target.Value2), CStr(edit(src)), vbBinaryCompare) <> 0 Then Fail "Данные изменились. Повторите предпросмотр."
    Next edit
    If mDevicePlan Then
        question = question & " " & batch.Count & " из " & mPlan.Count & " в щите «" & mPanel & "»?" & vbCrLf & mBook.Name
    Else
        question = question & " все изменения (" & mPlan.Count & ") в щите «" & mPanel & "»?" & vbCrLf & _
            mBook.Name & vbCrLf & "Фильтр отчёта не меняет состав правок. Сохраните книгу самостоятельно."
    End If
    If Not SX_Quiet Then
        If MsgBox(question, vbQuestion + vbYesNo + vbDefaultButton2, "Проектирование") <> vbYes Then Exit Sub
    End If
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    If batch.Count > 1 Then Application.Calculation = xlCalculationManual
    For Each edit In batch
        Set target = mBook.Worksheets(edit(0)).Cells(edit(1), edit(2))
        PutValue target, edit(dest)
        completed = completed + 1
        If StrComp(CStr(target.Value2), CStr(edit(dest)), vbBinaryCompare) <> 0 Then Fail "Excel изменил значение при записи."
    Next edit
    If Application.Calculation <> calc Then Application.Calculation = calc
    a = ReadScheme(mBook)
    If Not undoing Then
        For Each edit In batch
            If edit(0) = LOADS Then
                If Txt(a(edit(5), 22)) <> "L" & CStr(edit(4)) Then Fail "Фаза не обновилась. Проверьте формулу G в «Нагрузка_щитов»."
            End If
        Next edit
    End If
    RememberState
    completed = 0
    If Not undoing Then
        Set mWritten = batch
        SX_LastMsg = "Изменено ячеек — " & batch.Count & ". Проверьте и сохраните «" & mBook.Name & "»."
        mView.Buttons("SX_Apply").Caption = "Отменить запись"
    Else
        Set mWritten = Nothing
        SX_LastMsg = "Восстановлено ячеек — " & batch.Count & "."
        mView.Buttons("SX_Apply").Caption = IIf(mDevicePlan, "Применить отмеченные", "Применить снова")
    End If
    mView.Range("B7").Value2 = SX_LastMsg
    Application.ScreenUpdating = screen
    Application.EnableEvents = events
    Exit Sub
problem:
    message = Err.Description
    On Error Resume Next
    If completed > 0 Then
        For i = completed To 1 Step -1
            Err.Clear
            edit = batch(i)
            PutValue mBook.Worksheets(edit(0)).Cells(edit(1), edit(2)), edit(src)
            If Err.Number <> 0 Then rollbackFailed = True
        Next i
        If rollbackFailed Then
            message = message & " Не удалось вернуть все ячейки. Проверьте книгу до сохранения."
        Else
            message = message & " Правки отменены."
        End If
    End If
    If Application.Calculation <> calc Then Application.Calculation = calc
    Application.ScreenUpdating = screen
    Application.EnableEvents = events
    Warn message
End Sub

Private Function DevicePlan(ByVal wb As Workbook, ByRef a As Variant, ByVal p As String, ByVal colId As String, _
        ByVal what As String, ByVal replacement As String) As Long
    Dim cols As Variant, c As Variant, r As Long, dest As Long, rows As New Collection, edits As New Collection
    Dim ws As Worksheet, blocked As Long, rowLabel As String, note As String, cell As Range
    If what = "" Or replacement = "" Or what = replacement Then Fail "Укажите два разных непустых значения."
    If InStr("=+-@", Left$(replacement, 1)) > 0 Then Fail "Укажите обозначение устройства без знаков формулы."
    Select Case UCase$(colId)
        Case "E": cols = Array(5)
        Case "H": cols = Array(8)
        Case "I-K", "I:K": cols = Array(9, 10, 11)
        Case "I", "J", "K", "L": cols = Array(Asc(UCase$(colId)) - 64)
        Case Else: Fail "Доступны поля E, H, I, J, K, I-K и L."
    End Select
    For r = 3 To LASTROW
        If Txt(a(r, 1)) = p Then
            For Each c In cols
                If Txt(a(r, c)) = what Then
                    dest = c
                    If c = 8 Then dest = 5
                    Set cell = wb.Worksheets(SCHEME).Cells(r, dest)
                    rowLabel = "Замена"
                    note = ""
                    If c = 8 Then note = "Подбор H. В E было «" & Txt(a(r, 5)) & "»."
                    If c = 12 And (what = "-" Or Txt(a(r, 49)) = "") Then note = "Продолжение или конец модуля.": rowLabel = "Пропуск"
                    If c = 5 And (what = "авто" Or what = "+") Then note = "Для замены по результату подбора выберите H.": rowLabel = "Пропуск"
                    If cell.HasFormula Or cell.MergeCells Then note = "Формула или объединение.": rowLabel = "Пропуск"
                    If wb.Worksheets(SCHEME).ProtectContents And cell.Locked Then note = "Ячейка защищена.": rowLabel = "Пропуск"
                    If rowLabel = "Замена" Then
                        edits.Add Array(SCHEME, r, dest, a(r, dest), replacement), Letter(dest) & r
                    Else
                        blocked = blocked + 1
                    End If
                    rows.Add Array(rowLabel, Letter(dest) & r, a(r, 2), Txt(a(r, 18)), Txt(a(r, c)), IIf(rowLabel = "Замена", replacement, ""), note)
                End If
            Next c
        End If
    Next r
    Set ws = Report(wb, p, "Замена аппаратов", "К записи — " & edits.Count & ". Пропущено — " & blocked & ".", _
        "В столбце A отметьте нужные замены словом «Да». Кнопка применяет только видимые отмеченные строки.", _
        Array("Действие", "Ячейка", "Место", "Линия", "Было", "Стало", "Примечание"), Array(16, 13, 11, 20, 25, 25, 33), rows)
    If edits.Count = 0 Then ws.Range("B7").Value2 = "Нет подходящих ячеек. Проверьте поле и точное обозначение."
    AttachPlan wb, ws, p, edits, True
    DevicePlan = edits.Count
End Function

' Канал определяется парой «модуль, номер» в пределах выбранного щита.
' Пропуск номера оставляет свободное место. Знак "=" объединяет назначения.
Private Sub Issue(ByVal rows As Collection, ByRef a As Variant, ByVal r As Long, ByVal addr As String, _
        ByVal message As String, ByRef errors As Long, Optional ByVal severe As Boolean = True)
    Dim place As Variant, lineId As String, qf As String
    If r >= 3 Then
        place = a(r, 2)
        lineId = Txt(a(r, 18))
        qf = Txt(a(r, 7))
    End If
    If severe Then errors = errors + 1
    rows.Add Array(IIf(severe, "Ошибка", "Проверить"), addr, place, lineId, qf, message)
End Sub

Private Sub Channels(ByVal wb As Workbook, ByRef a As Variant, ByVal p As String, ByVal rows As Collection, _
        ByVal issues As Collection, ByRef errors As Long, ByRef summary As String)
    Dim limits As Object, modules As Object, taken As Object, cat As Variant, entry As Variant
    Dim r As Long, model As String, modName As String, mark As String, lineId As String, key As String
    Dim cap As Double, ch As Double, id As Variant, k As Long, node As Variant, nFree As Long, nRes As Long
    Dim nUsed As Long, status As String, warning As String, sameChannel As Boolean
    Set limits = Dict()
    Set modules = Dict()
    Set taken = Dict()
    cat = wb.Worksheets("Каталог").Range("A1:F500").Value2
    For r = 4 To 500
        If Txt(cat(r, 1)) = "Модуль" And Txt(cat(r, 3)) <> "" Then
            cap = Num(cat(r, 5))
            If cap >= 1 And cap <= LASTROW And cap = Fix(cap) Then limits(Txt(cat(r, 3))) = CLng(cap)
        End If
    Next r
    For r = 3 To LASTROW
        If Txt(a(r, 1)) <> p Then GoTo nextRow
        modName = Txt(a(r, 34))
        model = Txt(a(r, 35))
        mark = Txt(a(r, 14))
        lineId = Txt(a(r, 18))
        If modName = "" Then
            If mark = "=" Or mark = "р" Or IsNumeric(mark) Or Txt(a(r, 15)) <> "" Then
                Issue issues, a, r, "N" & r, "Укажите модуль в L перед назначением канала.", errors
                rows.Add Array("Ошибка", "", "", mark, r, lineId, "Нет модуля в L.")
            End If
            GoTo nextRow
        End If
        If Not modules.Exists(modName) Then
            cap = 0
            If limits.Exists(model) Then cap = limits(model)
            modules.Add modName, Array(model, cap, r)
            If cap = 0 Then
                Issue issues, a, r, "L" & r, "Для «" & model & "» не задано число каналов в «Каталог» E.", errors
                rows.Add Array("Ошибка", modName, model, "", r, lineId, "Проверьте модель и число каналов в каталоге.")
            End If
        End If
        node = modules(modName)
        cap = node(1)
        If Txt(a(r, 15)) = "" And mark = "" And lineId = "" Then GoTo nextRow
        ch = Num(a(r, 15))
        If mark = "б/к" And ch = 0 Then GoTo nextRow
        If ch < 1 Or ch <> Fix(ch) Or (cap > 0 And ch > cap) Then
            warning = "Проверьте номер канала в N и формулу O."
            If cap > 0 And ch > cap Then warning = "Канал " & ch & " превышает ёмкость модуля (" & cap & ")."
            Issue issues, a, r, "O" & r, modName & ". " & warning, errors
            rows.Add Array("Вне диапазона", modName, model, Txt(a(r, 15)), r, lineId, warning)
            GoTo nextRow
        End If
        key = modName & vbTab & CStr(ch)
        sameChannel = (mark = "=" And Txt(a(r - 1, 1)) = p And Txt(a(r - 1, 34)) = modName And Num(a(r - 1, 50)) = ch)
        If taken.Exists(key) Then
            entry = taken(key)
            If Not sameChannel Or entry(0) = "Резерв" Then
                entry(0) = "Конфликт"
                Issue issues, a, r, "N" & r, modName & ", канал " & ch & ". Уже назначен в строке " & entry(1) & ".", errors
            End If
            entry(1) = entry(1) & ", " & r
            If lineId <> "" Then entry(2) = entry(2) & ", " & lineId
            taken(key) = entry
        Else
            status = "Занят"
            If mark = "р" Then status = "Резерв"
            If mark = "=" Then
                status = "Конфликт"
                Issue issues, a, r, "N" & r, "Для «=» нужен предыдущий канал того же модуля.", errors
            End If
            If mark = "+" Or mark = "к" Then
                If lineId = "" Then lineId = "Общий кабель"
            End If
            taken.Add key, Array(status, CStr(r), lineId, Txt(a(r, 19)))
        End If
        If cap = 0 Then rows.Add Array("Проверить", modName, model, ch, r, lineId, "Ёмкость неизвестна.")
nextRow:
    Next r
    For Each id In modules.Keys
        node = modules(id)
        cap = node(1)
        For k = 1 To cap
            key = id & vbTab & k
            If taken.Exists(key) Then
                entry = taken(key)
                rows.Add Array(entry(0), id, node(0), k, entry(1), entry(2), entry(3))
                If entry(0) = "Резерв" Then
                    nRes = nRes + 1
                Else
                    nUsed = nUsed + 1
                End If
            Else
                rows.Add Array("Свободен", id, node(0), k, "", "", "")
                nFree = nFree + 1
            End If
        Next k
    Next id
    summary = "Модулей — " & modules.Count & ". Занято — " & nUsed & ". Резерв — " & nRes & _
        ". Свободно — " & nFree & ". Ошибок — " & errors & "."
End Sub

Private Function ChannelReport(ByVal wb As Workbook, ByRef a As Variant, ByVal p As String) As Long
    Dim rows As New Collection, issues As New Collection, errors As Long, msg As String, ws As Worksheet
    Channels wb, a, p, rows, issues, errors, msg
    Set ws = Report(wb, p, "Каналы KNX", msg, "Выберите модуль и состояние в фильтре. Общий канал «=» учтён один раз.", _
        Array("Состояние", "Модуль", "Модель", "Канал", "Строки", "Линии", "Назначение"), Array(20, 15, 21, 12, 14, 28, 43), rows)
    ChannelReport = rows.Count
End Function

Private Function CheckData(ByVal wb As Workbook, ByRef a As Variant, ByVal p As String, ByVal showReport As Boolean) As Long
    Dim seen As Object, src As Object, rows As New Collection, chan As New Collection, ws As Worksheet
    Dim r As Long, errors As Long, n As Long, lineId As String, s As String, msg As String, other As String
    Dim raw As Variant, colId As Variant, power As Boolean, sharedCable As Boolean, lastCable As Boolean
    Dim wording As String, hasPanel As Boolean
    Set seen = Dict()
    Set src = Dict()
    raw = wb.Worksheets(SOURCE).Range("D1:D" & LASTROW).Value2
    For r = 3 To LASTROW
        lineId = Txt(raw(r, 1))
        If lineId <> "" Then src(lineId) = CLng(src(lineId)) + 1
    Next r
    For r = 3 To LASTROW
        lineId = Txt(a(r, 18))
        If Txt(a(r, 1)) <> p Then
            lastCable = False
            If Txt(a(r, 1)) = "" And lineId <> "" Then Issue rows, a, r, "F" & r, "Линия без щита. Заполните «Разбивка_по_щитам» F.", errors, False
            GoTo nextRow
        End If
        hasPanel = True
        If Txt(a(r, 25)) = "вручную" Then
            lastCable = False
            GoTo nextRow
        End If
        sharedCable = (Txt(a(r, 14)) = "+" Or Txt(a(r, 14)) = "к")
        If sharedCable And Not lastCable And Txt(a(r, 17)) = "" Then Issue rows, a, r, "N" & r, "Нет общего кабеля в предыдущей строке щита.", errors
        lastCable = (Txt(a(r, 17)) <> "" Or (sharedCable And lastCable))
        If IsError(a(r, 18)) Then Issue rows, a, r, "R" & r, "Ошибка номера линии. Проверьте «Разбивка_по_щитам» H.", errors
        If lineId <> "" Then
            n = n + 1
            If Not src.Exists(lineId) Then
                Issue rows, a, r, "R" & r, "Линии нет в столбце D листа «Исходные данные».", errors
            ElseIf src(lineId) > 1 Then
                Issue rows, a, r, "R" & r, "Номер повторяется в столбце D листа «Исходные данные».", errors
            End If
            If seen.Exists(lineId) And Num(a(r, 40)) <> 1 Then Issue rows, a, r, "R" & r, "Повтор линии из строки " & seen(lineId) & ".", errors
            seen(lineId) = r
            power = (Num(a(r, 78)) <> 1 And Num(a(r, 88)) <> 1)
            If Txt(a(r, 19)) = "" Then Issue rows, a, r, "S" & r, "Нет наименования. Проверьте код или заполните ручное имя.", errors
            If power And Txt(a(r, 33)) = "" Then Issue rows, a, r, "E" & r, "Линия без автомата. Укажите начало группы в E.", errors
            If power And Txt(a(r, 22)) = "" Then Issue rows, a, r, "V" & r, "Нет фазы. Проверьте «Нагрузка_щитов» E.", errors
            If power And (Txt(a(r, 21)) = "" Or Txt(a(r, 20)) = "") Then Issue rows, a, r, "U" & r, "Не рассчитаны мощность или ток линии.", errors
            If Txt(a(r, 17)) = "" And Not sharedCable And Num(a(r, 88)) <> 1 Then Issue rows, a, r, "Q" & r, "Нет данных кабеля. Проверьте исходные данные линии.", errors
            If Num(a(r, 51)) = 1 And Txt(a(r, 16)) = "" Then Issue rows, a, r, "P" & r, "Укажите обозначение клеммы.", errors
        End If
        If Txt(a(r, 5)) <> "" And Txt(a(r, 8)) = "" Then Issue rows, a, r, "H" & r, "Автомат не подобран. Проверьте E и ток группы.", errors
        For Each colId In Array(31, 80, 87)
            If IsError(a(r, colId)) Then
                Issue rows, a, r, Letter(colId) & r, "Ошибка формулы проверки.", errors
            Else
                s = Txt(a(r, colId))
                If colId = 31 Then
                    ' В старых таблицах X ищет дубли сразу во всех щитах. Каналы проверяем отдельно.
                    s = Replace(s, "ДУБЛЬ КАНАЛА", "")
                    s = Replace(s, "ЛИШНИЙ КАНАЛ", "")
                    s = Trim$(Replace(s, "; ;", ";"))
                    If Left$(s, 1) = ";" Then s = Trim$(Mid$(s, 2))
                    If Right$(s, 1) = ";" Then s = Trim$(Left$(s, Len(s) - 1))
                End If
                If s <> "" And s <> "ok" And s <> "ОК" Then Issue rows, a, r, Letter(colId) & r, s, errors, (Num(a(r, 73)) = 2 Or colId = 87)
            End If
        Next colId
nextRow:
    Next r
    If Not hasPanel Or p = "" Then Fail "Щит «" & p & "» не найден."
    If n = 0 Then Issue rows, a, 0, "R", "Нет линий для построения. Проверьте разбивку и режим Y.", errors
    Channels wb, a, p, chan, rows, errors, other
    msg = "Линий для построения — " & n & ". Ошибок — " & errors & ". Предупреждений — " & rows.Count - errors & "."
    SX_LastMsg = msg
    If showReport Then
        wording = "Адреса относятся к листу «Однолинейка». После исправления повторите проверку."
        If rows.Count = 0 Then wording = "Замечаний по заполнению нет."
        Set ws = Report(wb, p, "Проверка щита", msg, wording, Array("Важность", "Ячейка", "Место", "Линия", "Автомат", "Что проверить"), _
            Array(18, 13, 11, 20, 15, 72), rows)
    End If
    CheckData = errors
End Function

' Токи из U без коэффициента спроса. Одна группа автомата перемещается целиком.
Private Function PhaseNo(ByVal phase As String) As Long
    Select Case phase
        Case "L1": PhaseNo = 1
        Case "L2": PhaseNo = 2
        Case "L3": PhaseNo = 3
    End Select
End Function

Private Function Highest(ByRef totals() As Double) As Double
    Highest = totals(1)
    If totals(2) > Highest Then Highest = totals(2)
    If totals(3) > Highest Then Highest = totals(3)
End Function

Private Function Imbalance(ByRef totals() As Double) As Double
    Dim low As Double, peak As Double
    peak = Highest(totals)
    If peak <= 0 Then Exit Function
    low = totals(1)
    If totals(2) < low Then low = totals(2)
    If totals(3) < low Then low = totals(3)
    Imbalance = (peak - low) / peak
End Function

Private Sub BalanceSection(ByRef a As Variant, ByRef loadsGrid As Variant, ByVal sourceRows As Object, _
        ByVal scope As String, ByVal keys As Collection, ByVal members As Object, ByVal pinned As Object, _
        ByVal rows As Collection, ByVal edits As Collection)
    Dim initialLoad(1 To 3) As Double, resultLoad(1 To 3) As Double
    Dim weight() As Double, order() As String, assigned() As Long, movable As Long
    Dim i As Long, j As Long, k As Long, ph As Long, best As Long, r As Variant, id As Variant
    Dim amps As Double, total As Double, lineId As String, dest As Long
    Dim phase As String, hasGain As Boolean, nLocked As Long
    Dim pass As Long, gain As Double, bestGain As Double, bestItem As Long, bestPhase As Long
    ReDim weight(1 To keys.Count)
    ReDim order(1 To keys.Count)
    ReDim assigned(1 To keys.Count)
    For Each id In keys
        total = 0
        For Each r In members(id)
            phase = Replace(Txt(a(r, 22)), " ", "")
            amps = Num(a(r, 21))
            total = total + amps
            For k = 1 To 3
                If InStr("," & phase & ",", ",L" & k & ",") > 0 Then
                    initialLoad(k) = initialLoad(k) + amps
                    If pinned.Exists(id) Then resultLoad(k) = resultLoad(k) + amps
                End If
            Next k
        Next r
        If Not pinned.Exists(id) And total > 0 Then
            movable = movable + 1
            j = movable
            Do While j > 1
                If weight(j - 1) >= total Then Exit Do
                weight(j) = weight(j - 1)
                order(j) = order(j - 1)
                j = j - 1
            Loop
            weight(j) = total
            order(j) = CStr(id)
        Else
            nLocked = nLocked + 1
        End If
    Next id
    For i = 1 To movable
        best = PhaseNo(Txt(a(members(order(i))(1), 22)))
        If best = 0 Then best = 1
        For k = 1 To 3
            If resultLoad(k) < resultLoad(best) - 0.000001 Then best = k
        Next k
        assigned(i) = best
        resultLoad(best) = resultLoad(best) + weight(i)
    Next i
    ' Уточнение жадной раскладки. Каждый перенос уменьшает сумму квадратов токов.
    For pass = 1 To 40
        bestGain = 0.000001
        bestItem = 0
        For i = 1 To movable
            For k = 1 To 3
                gain = weight(i) * (resultLoad(assigned(i)) - resultLoad(k) - weight(i))
                If gain > bestGain Then
                    bestGain = gain
                    bestPhase = k
                    bestItem = i
                End If
            Next k
        Next i
        If bestItem = 0 Then Exit For
        ph = assigned(bestItem)
        resultLoad(ph) = resultLoad(ph) - weight(bestItem)
        resultLoad(bestPhase) = resultLoad(bestPhase) + weight(bestItem)
        assigned(bestItem) = bestPhase
    Next pass
    hasGain = (Imbalance(resultLoad) + 0.000001 < Imbalance(initialLoad) And Highest(resultLoad) <= Highest(initialLoad) + 0.000001)
    If Not hasGain Then
        For k = 1 To 3
            resultLoad(k) = initialLoad(k)
        Next k
    End If
    For k = 1 To 3
        rows.Add Array("Итог", scope, "L" & k & ", А", "", Round(initialLoad(k), 2), Round(resultLoad(k), 2), "")
    Next k
    rows.Add Array("Итог", scope, "Перекос, %", "", Round(Imbalance(initialLoad) * 100, 2), Round(Imbalance(resultLoad) * 100, 2), _
        "Закреплено групп — " & nLocked)
    If Not hasGain Then Exit Sub
    For i = 1 To movable
        For Each r In members(order(i))
            If PhaseNo(Txt(a(r, 22))) <> assigned(i) Then
                lineId = Txt(a(r, 18))
                dest = sourceRows(lineId)
                rows.Add Array("Перенос", scope, lineId, Txt(a(r, 33)), Txt(a(r, 22)), "L" & assigned(i), _
                    "E" & dest & "    " & Format$(Num(a(r, 21)), "0.00") & " А")
                edits.Add Array(LOADS, dest, 5, loadsGrid(dest, 5), assigned(i), CLng(r))
            End If
        Next r
    Next i
End Sub

Private Function Balance(ByVal wb As Workbook, ByRef a As Variant, ByVal p As String) As Long
    Dim sourceRows As Object, members As Object, pinned As Object, sections As Object, areas As Object, busOf As Object
    Dim loadsGrid As Variant, r As Long, lineId As String, found As Long, bus As String, zone As String
    Dim rowLabel As Variant, rows As New Collection, edits As New Collection, ws As Worksheet, missing As Long
    Dim note As String, onePhase As Boolean, groupId As String, seen As Object, seg As String
    Set sourceRows = Dict()
    Set members = Dict()
    Set pinned = Dict()
    Set sections = Dict()
    Set areas = Dict()
    Set busOf = Dict()
    Set seen = Dict()
    loadsGrid = wb.Worksheets(LOADS).Range("A1:AJ" & LASTROW).Value2
    For r = 3 To LASTROW
        If Txt(loadsGrid(r, 3)) = p Then
            lineId = Txt(loadsGrid(r, 4))
            If sourceRows.Exists(lineId) Then
                sourceRows(lineId) = 0
            Else
                sourceRows(lineId) = r
            End If
        End If
    Next r
    For r = 3 To LASTROW
        If Txt(a(r, 1)) <> p Then GoTo nextRow
        groupId = Txt(a(r, 32))
        If groupId = "" Then groupId = "@" & r
        If Txt(a(r, 5)) <> "" Then
            busOf(groupId) = Txt(a(r, 4))
            If InStr(Txt(a(r, 8)), "3P") > 0 Or InStr(Txt(a(r, 8)), "4P") > 0 Then pinned(groupId) = True
        End If
        lineId = Txt(a(r, 18))
        If lineId = "" Or Num(a(r, 78)) = 1 Or Num(a(r, 88)) = 1 Then GoTo nextRow
        If Left$(lineId, 4) = "Ввод" Then
            If Num(a(r, 37)) = 1 Then onePhase = True
            GoTo nextRow
        End If
        If seen.Exists(lineId) Then
            pinned(groupId) = True
            pinned(seen(lineId)) = True
            GoTo nextRow
        End If
        seen.Add lineId, groupId
        found = 0
        If sourceRows.Exists(lineId) Then found = sourceRows(lineId)
        bus = Txt(a(r, 4))
        If bus = "" And busOf.Exists(groupId) Then bus = busOf(groupId)
        If bus = "" Then bus = "основная"
        seg = "1"
        If found > 0 Then
            If Txt(loadsGrid(found, 36)) <> "" Then seg = Txt(loadsGrid(found, 36))
            If Txt(loadsGrid(found, 5)) <> "" Or Txt(loadsGrid(found, 7)) <> Txt(a(r, 22)) Then pinned(groupId) = True
            If wb.Worksheets(LOADS).Cells(found, 5).HasFormula Then pinned(groupId) = True
        Else
            pinned(groupId) = True
        End If
        zone = "Секция " & seg & ", " & bus
        If Not members.Exists(groupId) Then
            members.Add groupId, New Collection
            areas.Add groupId, zone
            If Not sections.Exists(zone) Then sections.Add zone, New Collection
            sections(zone).Add groupId
        ElseIf areas(groupId) <> zone Then
            Fail "Группа " & Txt(a(r, 33)) & " относится к разным секциям или шинам. Проверьте столбец D и секции."
        End If
        members(groupId).Add r
        If Num(a(r, 37)) <> 1 Or PhaseNo(Txt(a(r, 22))) = 0 Or Txt(a(r, 32)) = "" Then pinned(groupId) = True
        If Txt(a(r, 25)) = "вручную" Or Num(a(r, 21)) <= 0 Then pinned(groupId) = True
        If Num(a(r, 21)) > 0 And InStr(Txt(a(r, 22)), "L") = 0 Then missing = missing + 1
nextRow:
    Next r
    If onePhase Then Fail "В щите есть однофазный ввод. Проверьте питание перед перераспределением."
    If missing > 0 Then Fail "У " & missing & " линий с током не определена фаза. Выполните проверку щита."
    For Each rowLabel In sections.Keys
        BalanceSection a, loadsGrid, sourceRows, CStr(rowLabel), sections(rowLabel), members, pinned, rows, edits
    Next rowLabel
    note = "Токи U без Кс. Перекос = (максимум - минимум) / максимум. Запись в «Нагрузка_щитов» E."
    If edits.Count = 0 Then note = "Улучшения без роста максимального тока не найдено. Ручные фазы и трёхфазные группы закреплены."
    Set ws = Report(wb, p, "Баланс фаз", "Переносов — " & edits.Count & ". Сравнение по секциям и шинам.", note, _
        Array("Действие", "Секция и шина", "Линия или итог", "Автомат", "До", "После", "Ячейка и ток"), Array(16, 25, 23, 16, 14, 14, 26), rows)
    AttachPlan wb, ws, p, edits
    Balance = edits.Count
End Function

' Сопоставление по номеру линии. Для повторов важен порядок в пределах одной линии.
' Отдельные места без линии сверяем по номеру места, в том числе каналы резерва.
Private Function IndexRows(ByRef a As Variant, ByVal p As String) As Object
    Dim byLine As Object, count As Object, r As Long, lineId As String, key As String, found As Boolean
    Set byLine = Dict()
    Set count = Dict()
    For r = 3 To LASTROW
        If Txt(a(r, 1)) = p Then
            found = True
            lineId = Txt(a(r, 18))
            If Len(lineId) > 0 Then
                key = "L" & lineId
            Else
                If Txt(a(r, 4)) & Txt(a(r, 5)) & Txt(a(r, 9)) & Txt(a(r, 10)) & Txt(a(r, 11)) & _
                        Txt(a(r, 12)) & Txt(a(r, 14)) & Txt(a(r, 16)) & Txt(a(r, 25)) = "" Then GoTo nextRow
                key = "P" & Txt(a(r, 2))
            End If
            count(key) = CLng(count(key)) + 1
            byLine.Add key & vbTab & count(key), r
        End If
nextRow:
    Next r
    If Not found Then Fail "В редакции нет щита «" & p & "». Проверьте имя щита."
    Set IndexRows = byLine
End Function

Private Function DisplayValue(ByVal v As Variant) As Variant
    If IsError(v) Then
        DisplayValue = "Ошибка Excel " & CStr(v)
    ElseIf IsEmpty(v) Then
        DisplayValue = ""
    Else
        DisplayValue = v
    End If
End Function

Private Function Different(ByVal x As Variant, ByVal y As Variant) As Boolean
    If VarType(x) = vbDouble And VarType(y) = vbDouble Then
        Different = Abs(x - y) > 0.0000001
    Else
        Different = StrComp(CStr(x), CStr(y), vbBinaryCompare) <> 0
    End If
End Function

Private Function CompareBook(ByVal wb As Workbook, ByRef a As Variant, ByVal p As String, ByVal path As String) As Long
    Dim prev As Workbook, opened As Workbook, oldGrid As Variant, own As Boolean, prevName As String
    Dim newer As Object, older As Object, key As Variant, oldRow As Long, r As Long, c As Variant, lineId As String
    Dim fields As Variant, rows As New Collection, ws As Worksheet, captionText As String, message As String
    Dim added As Long, removed As Long, changed As Long, countBefore As Long
    On Error GoTo problem
    For Each opened In Application.Workbooks
        If opened.FullName = path Or opened.Name = path Then
            Set prev = opened
            Exit For
        End If
    Next opened
    If prev Is Nothing Then
        If Right$(path, 5) <> ".xlsx" Then Fail "Выберите предыдущую книгу в формате XLSX."
        Set prev = Application.Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, _
            IgnoreReadOnlyRecommended:=True, AddToMru:=False, Notify:=False)
        own = True
    End If
    If prev Is wb Then Fail "Выберите другую редакцию щита."
    prevName = prev.Name
    oldGrid = ReadScheme(prev)
    If own Then
        prev.Close False
        own = False
    End If
    Set older = IndexRows(oldGrid, p)
    Set newer = IndexRows(a, p)
    fields = Array(2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 19, 20, 21, 22, 25, 29, 79, 86, 89)
    For Each key In newer.Keys
        r = newer(key)
        lineId = Txt(a(r, 18))
        If lineId = "" Then lineId = "Место " & Txt(a(r, 2))
        If Not older.Exists(key) Then
            added = added + 1
            rows.Add Array("Добавлена", lineId, "", r, "Строка", "", Txt(a(r, 19)) & " " & Txt(a(r, 30)))
        Else
            oldRow = older(key)
            countBefore = rows.Count
            For Each c In fields
                If Different(oldGrid(oldRow, c), a(r, c)) Then
                    captionText = Split(Replace(Txt(a(2, c)), vbCr, "") & vbLf, vbLf)(0)
                    rows.Add Array("Изменено", lineId, oldRow, r, Letter(c) & "  " & captionText, _
                        DisplayValue(oldGrid(oldRow, c)), DisplayValue(a(r, c)))
                End If
            Next c
            If rows.Count > countBefore Then changed = changed + 1
        End If
    Next key
    For Each key In older.Keys
        If Not newer.Exists(key) Then
            oldRow = older(key)
            lineId = Txt(oldGrid(oldRow, 18))
            If lineId = "" Then lineId = "Место " & Txt(oldGrid(oldRow, 2))
            removed = removed + 1
            rows.Add Array("Удалена", lineId, oldRow, "", "Строка", Txt(oldGrid(oldRow, 19)) & " " & Txt(oldGrid(oldRow, 30)), "")
        End If
    Next key
    Set ws = Report(wb, p, "Сравнение редакций", "Строк добавлено — " & added & ". Удалено — " & removed & ". Изменено — " & changed & ".", _
        "Предыдущая редакция — «" & prevName & "». В столбце «Стало» показана активная книга.", _
        Array("Изменение", "Линия", "Стр. до", "Стр. после", "Поле", "Было", "Стало"), Array(18, 19, 12, 15, 24, 34, 34), rows)
    CompareBook = rows.Count
    Exit Function
problem:
    message = Err.Description
    On Error Resume Next
    If own Then prev.Close False
    On Error GoTo 0
    Fail message
End Function

' ---------------------------------------------------------------- Дополнительные контакты
Private Function ContactTab(ByVal wb As Workbook, ByVal create As Boolean) As Worksheet
    Dim ws As Worksheet, relock As Boolean, protectWindows As Boolean, message As String
    Dim names As Variant, widths As Variant, i As Long
    On Error Resume Next
    Set ws = wb.Worksheets(CONTACTS)
    On Error GoTo problem
    names = Array("Щит", "Место", "Тип", "Обозначение", "Выводы", "Артикул", "Ширина, мм", "Линия")
    If Not ws Is Nothing Then
        For i = 0 To 7
            If Txt(ws.Cells(1, i + 1).Value2) <> names(i) Then Fail "Проверьте заголовок " & Letter(i + 1) & "1 на листе «" & CONTACTS & "»."
        Next i
    ElseIf create Then
        protectWindows = wb.ProtectWindows
        If wb.ProtectStructure Then
            wb.Unprotect "sx"
            relock = True
        End If
        Set ws = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        ws.Name = CONTACTS
        If relock Then
            wb.Protect "sx", Structure:=True, Windows:=protectWindows
            relock = False
        End If
        widths = Array(21, 12, 24, 21, 23, 24, 18, 24)
        For i = 0 To 7
            ws.Columns(i + 1).ColumnWidth = widths(i)
        Next i
        With ws.Range("A1:H1")
            .Value2 = names
            .RowHeight = 24
            .Font.Bold = True
            .Font.Color = vbWhite
            .Interior.Color = RGB(35, 59, 80)
            .VerticalAlignment = xlCenter
            .HorizontalAlignment = xlCenter
        End With
        If Application.Visible Then
            ActiveWindow.SplitRow = 1
            ActiveWindow.FreezePanes = True
        End If
    End If
    Set ContactTab = ws
    Exit Function
problem:
    message = Err.Description
    On Error Resume Next
    If relock Then wb.Protect "sx", Structure:=True, Windows:=protectWindows
    On Error GoTo 0
    Fail message
End Function

Private Function ContactHead(ByRef a As Variant, ByVal r As Long) As Long
    Dim p As String, groupId As String
    If r < 3 Or r > LASTROW Then Fail "Выберите строку автомата на листе «Однолинейка»."
    p = Txt(a(r, 1))
    groupId = Txt(a(r, 32))
    If p = "" Or groupId = "" Or Txt(a(r, 25)) = "вручную" Then Fail "В этой строке нет группы автомата."
    Do While r >= 3
        If Txt(a(r, 1)) <> p Or Txt(a(r, 32)) <> groupId Then Exit Do
        If Txt(a(r, 5)) <> "" Then
            If Txt(a(r, 8)) = "" Or Left$(Txt(a(r, 8)), 2) = "QS" Or Left$(Txt(a(r, 36)), 2) <> "QF" Then _
                Fail "Выберите автомат QF или дифавтомат QFD."
            If Num(a(r, 2)) <= 0 Or Num(a(r, 2)) <> Fix(Num(a(r, 2))) Then Fail "Проверьте номер места в B."
            ContactHead = r
            Exit Function
        End If
        r = r - 1
    Loop
    Fail "Не найдено начало группы. Проверьте столбец E."
End Function

Private Function ContactKind(ByVal kind As String) As String
    Select Case Trim$(kind)
        Case "НО", "1": ContactKind = "НО"
        Case "НЗ", "2": ContactKind = "НЗ"
        Case "Переключающий", "3": ContactKind = "Переключающий"
        Case Else: Fail "Выберите НО, НЗ или переключающий контакт."
    End Select
End Function

Private Function LastContact(ByVal ws As Worksheet) As Long
    Dim c As Long, n As Long
    For c = 1 To 8
        n = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
        If n > LastContact Then LastContact = n
    Next c
End Function

Private Function ExistingContact(ByVal ws As Worksheet, ByRef a As Variant, ByVal r As Long, ByRef qty As Long, _
        Optional ByVal tag As String = "", Optional ByVal pins As String = "") As Long
    Dim data As Variant, i As Long
    If ws Is Nothing Then Exit Function
    data = ws.Range("A1:H" & LastContact(ws)).Value2
    For i = 2 To UBound(data, 1)
        If Txt(data(i, 1)) = Txt(a(r, 1)) And Num(data(i, 2)) = Num(a(r, 2)) Then
            If ExistingContact = 0 Then ExistingContact = i
            qty = qty + 1
            If tag <> "" Then
                If Txt(data(i, 8)) <> "" And Txt(data(i, 8)) <> Txt(a(r, 18)) Then _
                    Fail "У места изменилась линия. Проверьте строку " & i & " листа «" & CONTACTS & "»."
                If Txt(data(i, 4)) = tag And Txt(data(i, 5)) = pins Then _
                    Fail "Это обозначение с такими выводами уже есть в строке " & i & "."
            End If
        End If
    Next i
End Function

Private Sub GoContact(ByVal ws As Worksheet, ByVal r As Long)
    If ws.FilterMode Then ws.ShowAllData
    ws.Parent.Activate
    ws.Activate
    Application.Goto ws.Cells(r, 3), True
End Sub

Public Sub SX_AddContact()
    Dim wb As Workbook, ws As Worksheet, a As Variant, r As Long, first As Long, n As Long, answer As Long
    Dim title As String, kind As String, tag As String, pins As String, article As String, mm As String
    Dim pos As Long, p As String, place As Double, optionalValue As Variant
    On Error GoTo problem
    Set wb = ActiveWorkbook
    a = ReadScheme(wb)
    Set ws = ContactTab(wb, False)
    r = ActiveCell.Row
    If ActiveSheet.Name = CONTACTS Then
        If r < 2 Or Txt(ws.Cells(r, 1).Value2) = "" Then Fail "Выберите строку дополнительного контакта."
        p = Txt(ws.Cells(r, 1).Value2)
        place = Num(ws.Cells(r, 2).Value2)
        For pos = 3 To LASTROW
            If Txt(a(pos, 1)) = p And Num(a(pos, 2)) = place Then Exit For
        Next pos
        If pos > LASTROW Then Fail "Место не найдено в щите. Проверьте A и B."
        If Txt(ws.Cells(r, 8).Value2) <> "" And Txt(ws.Cells(r, 8).Value2) <> Txt(a(pos, 18)) Then _
            Fail "Линия на этом месте изменилась. Сверьте H с R на листе «Однолинейка»."
        If ContactHead(a, pos) <> pos Then Fail "На этом месте больше нет начала группы."
        Application.Goto wb.Worksheets(SCHEME).Cells(pos, 5), True
        Exit Sub
    End If
    If ActiveSheet.Name <> SCHEME Then Fail "Выберите строку на листе «Однолинейка» или «Доп_контакты»."
    r = ContactHead(a, r)
    first = ExistingContact(ws, a, r, n)
    title = Txt(a(r, 1)) & ", место " & Txt(a(r, 2)) & ", " & Txt(a(r, 36))
    If n > 0 Then
        answer = vbYes
        If Not SX_Quiet Then answer = MsgBox("Дополнительных контактов — " & n & "." & vbCrLf & _
            "Да — перейти к контактам. Нет — добавить ещё один.", vbYesNoCancel + vbQuestion, title)
        If answer = vbCancel Then Exit Sub
        If answer = vbYes Then
            GoContact ws, first
            Exit Sub
        End If
    End If
    If SX_Quiet Then Fail "Передайте данные через SX_ContactAddTo."
    kind = Trim$(InputBox("Укажите тип или его номер." & vbCrLf & "1 — НО" & vbCrLf & "2 — НЗ" & vbCrLf & "3 — Переключающий", title, "НО"))
    If kind = "" Then Exit Sub
    kind = ContactKind(kind)
    tag = Trim$(InputBox("Укажите обозначение контакта.", title, Txt(a(r, 36)) & "." & (n + 1)))
    If tag = "" Then Exit Sub
    pins = Trim$(InputBox("Введите номера выводов по маркировке аппарата.", title))
    If pins = "" Then Exit Sub
    optionalValue = Application.InputBox("Укажите артикул. На эскизе можно оставить прочерк.", title, "-", Type:=2)
    If VarType(optionalValue) = vbBoolean Then Exit Sub
    article = Txt(optionalValue)
    optionalValue = Application.InputBox("Укажите ширину в мм по данным изготовителя. На эскизе можно оставить прочерк.", title, "-", Type:=2)
    If VarType(optionalValue) = vbBoolean Then Exit Sub
    mm = Txt(optionalValue)
    mm = Replace(Replace(mm, ".", Application.DecimalSeparator), ",", Application.DecimalSeparator)
    pos = SX_ContactAddTo(wb, r, kind, tag, pins, article, mm)
    If pos > 0 Then GoContact wb.Worksheets(CONTACTS), pos
    Exit Sub
problem:
    Warn Err.Description
End Sub

' Возвращает номер созданной строки. Никаких правок до проверки всех полей.
Public Function SX_ContactAddTo(ByVal wb As Workbook, ByVal schemeRow As Long, ByVal kind As String, ByVal tag As String, _
        ByVal pins As String, ByVal article As String, ByVal widthMm As Variant) As Long
    Dim ws As Worksheet, a As Variant, r As Long, n As Long, target As Long, first As Long
    Dim data(1 To 1, 1 To 8) As Variant, message As String, written As Boolean
    On Error GoTo problem
    a = ReadScheme(wb)
    If wb.ReadOnly Then Fail "Книга открыта только для чтения."
    r = ContactHead(a, schemeRow)
    kind = ContactKind(kind)
    tag = Trim$(tag)
    pins = Trim$(pins)
    article = Trim$(article)
    If tag = "" Or pins = "" Then Fail "Укажите обозначение и выводы."
    If article = "-" Then article = ""
    If Txt(widthMm) <> "" And Txt(widthMm) <> "-" Then
        If Num(widthMm) <= 0 Then Fail "Введите ширину в миллиметрах больше нуля. Для эскиза оставьте прочерк."
        data(1, 7) = Num(widthMm)
    End If
    Set ws = ContactTab(wb, False)
    first = ExistingContact(ws, a, r, n, tag, pins)
    If ws Is Nothing Then Set ws = ContactTab(wb, True)
    If ws.ProtectContents Then Fail "Лист «Доп_контакты» защищён от записи."
    target = LastContact(ws) + 1
    If target > ws.Rows.Count Then Fail "Нет свободной строки для контакта."
    data(1, 1) = "'" & Txt(a(r, 1))
    data(1, 2) = Num(a(r, 2))
    data(1, 3) = kind
    data(1, 4) = "'" & tag
    data(1, 5) = "'" & pins
    If article <> "" Then data(1, 6) = "'" & article
    If Txt(a(r, 18)) <> "" Then data(1, 8) = "'" & Txt(a(r, 18))
    With ws.Range("C" & target).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="НО,НЗ,Переключающий"
        .InCellDropdown = True
        .IgnoreBlank = False
        .ErrorMessage = "Выберите тип контакта из списка."
        .ShowError = True
    End With
    With ws.Range("G" & target).Validation
        .Delete
        .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlGreater, Formula1:="0"
        .IgnoreBlank = True
        .ErrorMessage = "Введите ширину в миллиметрах больше нуля."
        .ShowError = True
    End With
    ws.Range("D" & target & ":F" & target).NumberFormat = "@"
    ws.Range("A" & target & ":H" & target).Value2 = data
    written = True
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range("A1:H" & target).AutoFilter
    SX_ContactAddTo = target
    SX_LastMsg = "Контакт добавлен. Строка " & target & "."
    If article = "" Or IsEmpty(data(1, 7)) Then Warn SX_LastMsg & " Перед выпуском уточните артикул и ширину."
    Exit Function
problem:
    message = Err.Description
    On Error Resume Next
    If written Then ws.Range("A" & target & ":H" & target).ClearContents
    SX_ContactAddTo = -1
    Warn message
End Function

' Сводный отчёт. Ни одной позиции не добавляем в товарные итоги второй раз.
' Сверяем строки принятой спецификации (E, H) с отдельным подсчётом по контактам.
Public Sub SX_AuxSummary(ByVal wb As Workbook, ByVal report As Workbook)
    Static lastReport As Workbook, processed As Object
    Dim ws As Worksheet, spec As Worksheet, result As Worksheet, values As Variant, data As Variant
    Dim byCode As Object, ids As Object, qty As Object, badQty As Object, entry As Variant, code As Variant
    Dim r As Long, n As Long, key As String, msg As String, unknown As String, delta As Double, endRow As Long
    If wb Is report Then Fail "Для сводного отчёта нужна отдельная книга."
    If Not lastReport Is report Then
        Set lastReport = report
        Set processed = Dict()
    End If
    If processed.Exists(wb.FullName) Then Exit Sub
    Set ws = ContactTab(wb, False)
    If ws Is Nothing Then Exit Sub
    n = LastContact(ws)
    If n < 2 Then Exit Sub
    Set byCode = Dict()
    Set ids = Dict()
    Set qty = Dict()
    Set badQty = Dict()
    unknown = "(нет артикула)"
    values = ws.Range("A1:H" & n).Value2
    For r = 2 To n
        If Txt(values(r, 1)) & Txt(values(r, 2)) & Txt(values(r, 3)) & Txt(values(r, 4)) & _
                Txt(values(r, 5)) & Txt(values(r, 6)) & Txt(values(r, 7)) & Txt(values(r, 8)) = "" Then GoTo nextContact
        code = Txt(values(r, 6))
        If code = "" Or code = "-" Then code = unknown
        key = Txt(values(r, 1)) & vbTab & Txt(values(r, 2)) & vbTab & Txt(values(r, 4)) & vbTab & Txt(values(r, 5))
        If Txt(values(r, 4)) = "" Or Txt(values(r, 5)) = "" Then key = key & vbTab & r
        If ids.Exists(key) Then
            entry = byCode(ids(key))
            entry(3) = entry(3) + 1
            byCode(ids(key)) = entry
            GoTo nextContact
        End If
        ids.Add key, code
        If Not byCode.Exists(code) Then byCode.Add code, Array(0&, "", 0&, 0&, 0&)
        entry = byCode(code)
        entry(0) = entry(0) + 1
        If entry(1) <> "" Then entry(1) = entry(1) & ", "
        entry(1) = entry(1) & r
        If Num(values(r, 7)) <= 0 Then entry(2) = entry(2) + 1
        If Txt(values(r, 1)) = "" Or Num(values(r, 2)) <= 0 Or Txt(values(r, 4)) = "" Or Txt(values(r, 5)) = "" Then entry(4) = entry(4) + 1
        byCode(code) = entry
nextContact:
    Next r
    If byCode.Count = 0 Then Exit Sub
    On Error Resume Next
    Set spec = wb.Worksheets("Спецификация")
    Set result = report.Worksheets("Допконтакты")
    On Error GoTo 0
    If Not spec Is Nothing Then
        endRow = Application.Max(160, spec.Cells(spec.Rows.Count, 8).End(xlUp).Row)
        data = spec.Range("E1:H" & endRow).Value2
        For r = 4 To endRow
            code = Txt(data(r, 1))
            If byCode.Exists(code) And code <> unknown Then
                If IsNumeric(data(r, 4)) And Txt(data(r, 4)) <> "" Then
                    qty(code) = Num(qty(code)) + Num(data(r, 4))
                Else
                    badQty(code) = True
                End If
            End If
        Next r
    End If
    If result Is Nothing Then
        Set result = report.Worksheets.Add(After:=report.Sheets(report.Sheets.Count))
        result.Name = "Допконтакты"
        result.Range("A1:G1").Value2 = Array("Книга", "Артикул", "По контактам, шт.", "По спецификации, шт.", _
            "Контакты минус спецификация, шт.", "Проверка", "Строки листа Доп_контакты")
        result.Range("A1:G1").Font.Bold = True
    End If
    n = result.Cells(result.Rows.Count, 1).End(xlUp).Row
    For Each code In byCode.Keys
        entry = byCode(code)
        n = n + 1
        result.Cells(n, 1).Value2 = "'" & wb.Name
        result.Cells(n, 2).Value2 = "'" & code
        result.Cells(n, 3).Value2 = entry(0)
        msg = ""
        If code = unknown Then
            msg = "Уточнить артикул. "
        ElseIf spec Is Nothing Then
            msg = "Нет листа «Спецификация». "
        ElseIf badQty.Exists(code) Then
            msg = "Проверить количество в спецификации. "
        Else
            delta = entry(0) - Num(qty(code))
            result.Cells(n, 4).Value2 = Num(qty(code))
            result.Cells(n, 5).Value2 = delta
            If delta > 0 Then msg = "В спецификации меньше. "
            If delta < 0 Then msg = "В спецификации больше. "
        End If
        If entry(2) > 0 Then msg = msg & "Уточнить ширину у " & entry(2) & " шт. "
        If entry(3) > 0 Then msg = msg & "Исключено дублей — " & entry(3) & ". "
        If entry(4) > 0 Then msg = msg & "Неполных записей — " & entry(4) & ". "
        If msg = "" Then
            msg = "Совпадает"
        Else
            result.Cells(n, 6).Interior.Color = RGB(255, 235, 181)
        End If
        result.Cells(n, 6).Value2 = Trim$(msg)
        result.Cells(n, 7).Value2 = "'" & Left$(entry(1), 32766)
    Next code
    processed.Add wb.FullName, True
End Sub
