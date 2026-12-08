Attribute VB_Name = "SX_RowNodes"
' v3.12. Узлы вводятся только в CL:CR листа «Однолинейка».
Option Explicit
Option Compare Text

Private Const SCHEME As String = "Однолинейка"
Private Const BLOCK As String = "CL2:CR1000"
Private Const TYPES As String = "УЗИП,Ввод KV,ИБП,HeatingBOX"
Private Const WARNING As String = "Проверьте место"
Private Const OVERLAP As String = "Пересечение узлов"

Private Type SheetLock
    active As Boolean
    contents As Boolean
    shapes As Boolean
    scenarios As Boolean
    uiOnly As Boolean
    selection As Long
    autoFilter As Boolean
    outline As Boolean
    pivot As Boolean
    cells As Boolean
    cols As Boolean
    rows As Boolean
    insCols As Boolean
    insRows As Boolean
    insLinks As Boolean
    delCols As Boolean
    delRows As Boolean
    sort As Boolean
    filtering As Boolean
    tables As Boolean
End Type

Private Sub RememberLock(ByVal ws As Worksheet, ByRef state As SheetLock)
    With state
        .contents = ws.ProtectContents
        .shapes = ws.ProtectDrawingObjects
        .scenarios = ws.ProtectScenarios
        .active = .contents Or .shapes Or .scenarios
        If Not .active Then Exit Sub
        .uiOnly = ws.ProtectionMode
        .selection = ws.EnableSelection
        .autoFilter = ws.EnableAutoFilter
        .outline = ws.EnableOutlining
        .pivot = ws.EnablePivotTable
        .cells = ws.Protection.AllowFormattingCells
        .cols = ws.Protection.AllowFormattingColumns
        .rows = ws.Protection.AllowFormattingRows
        .insCols = ws.Protection.AllowInsertingColumns
        .insRows = ws.Protection.AllowInsertingRows
        .insLinks = ws.Protection.AllowInsertingHyperlinks
        .delCols = ws.Protection.AllowDeletingColumns
        .delRows = ws.Protection.AllowDeletingRows
        .sort = ws.Protection.AllowSorting
        .filtering = ws.Protection.AllowFiltering
        .tables = ws.Protection.AllowUsingPivotTables
    End With
End Sub

Private Sub RestoreLock(ByVal ws As Worksheet, ByRef state As SheetLock)
    With state
        If Not .active Then Exit Sub
        ws.Protect Password:="sx", DrawingObjects:=.shapes, Contents:=.contents, Scenarios:=.scenarios, _
            UserInterfaceOnly:=.uiOnly, AllowFormattingCells:=.cells, AllowFormattingColumns:=.cols, _
            AllowFormattingRows:=.rows, AllowInsertingColumns:=.insCols, AllowInsertingRows:=.insRows, _
            AllowInsertingHyperlinks:=.insLinks, AllowDeletingColumns:=.delCols, AllowDeletingRows:=.delRows, _
            AllowSorting:=.sort, AllowFiltering:=.filtering, AllowUsingPivotTables:=.tables
        If ws.EnableSelection <> .selection Then ws.EnableSelection = .selection
        If ws.EnableAutoFilter <> .autoFilter Then ws.EnableAutoFilter = .autoFilter
        If ws.EnableOutlining <> .outline Then ws.EnableOutlining = .outline
        If ws.EnablePivotTable <> .pivot Then ws.EnablePivotTable = .pivot
    End With
End Sub

Private Sub Fail(ByVal txt As String)
    Err.Raise vbObjectError + 713, "Узлы в строках", txt
End Sub

Private Function Headers() As Variant
    Headers = Array("Узел", "Что заполнить", "Обозначение", "Характеристика", "Артикул", "Кол-во", "Подпись")
End Function

Private Function ExistsAlready(ByVal ws As Worksheet) As Boolean
    Dim area As Range, cellsFound As Range, v As Variant, h As Variant, i As Long, merged As Variant
    Set area = ws.Range(BLOCK)
    merged = area.MergeCells
    If IsNull(merged) Then Fail "В CL:CR есть объединённые ячейки. Данные не изменены."
    If merged Then Fail "В CL:CR есть объединённые ячейки. Данные не изменены."
    If Application.CountA(area) > 0 Then
        h = Headers()
        v = ws.Range("CL2:CR2").Value2
        For i = 1 To 7
            If IsError(v(1, i)) Then Fail "В CL:CR уже есть другие данные. Они не изменены."
            If CStr(v(1, i)) <> h(i - 1) Then Fail "В CL:CR уже есть другие данные. Они не изменены."
        Next i
        If Not ws.Range("CM3").HasFormula Or Not ws.Range("CM1000").HasFormula Then _
            Fail "В CL:CR уже есть записи. Проверьте формулы в CM. Данные не изменены."
        ExistsAlready = True
        Exit Function
    End If
    On Error Resume Next
    Set cellsFound = area.SpecialCells(xlCellTypeAllValidation)
    If cellsFound Is Nothing Then Set cellsFound = area.SpecialCells(xlCellTypeComments)
    On Error GoTo 0
    If Not cellsFound Is Nothing Then Fail "В CL:CR есть примечания или правила ввода. Данные не изменены."
End Function

Private Function Quoted(ByVal txt As String) As String
    Quoted = Chr$(34) & txt & Chr$(34)
End Function

Private Function Roles(ByVal index As Long) As Variant
    Select Case index
        Case 0: Roles = Array("1/3  FU · предохранитель", "2/3  FV · УЗИП", "3/3  Резерв узла")
        Case 1: Roles = Array("1/2  QF · вводной автомат", "2/2  KV · функция и уставка")
        Case 2: Roles = Array("1/6  QF · питание ИБП", "2/6  XT · на ИБП", "3/6  Переключатель байпаса", _
                             "4/6  ИБП · имя шины в CN", "5/6  XT · от ИБП", "6/6  QF · возврат")
        Case 3: Roles = Array("HB · 4 или 1, кабель 1 в CR", "HB · кабель 2 в CR")
    End Select
End Function

' Начало узла отмечается один раз. Для продолжения проверяем щит, номер места и лист.
Private Function RoleFormula(ByVal rowNo As Long) As String
    Dim names As Variant, labels As Variant, code As Long, delta As Long, test As String
    Dim expr As String, earlier As String, ref As String, label As String, invalid As String
    names = Split(TYPES, ",")
    expr = Quoted("")
    For delta = 5 To 0 Step -1
        If rowNo - delta >= 3 Then
            ref = "R"
            If delta > 0 Then ref = "R[-" & delta & "]"
            For code = 0 To 3
                labels = Roles(code)
                If delta <= UBound(labels) Then
                    test = ref & "C90=" & Quoted(CStr(names(code)))
                    label = Quoted(CStr(labels(delta)))
                    If delta > 0 Then
                        If code = 3 Then test = "AND(" & test & "," & ref & "C95<>1)"
                        If earlier <> "" Then earlier = earlier & ","
                        earlier = earlier & test
                        invalid = "AND(RC1<>" & Quoted("") & "," & ref & "C1<>" & Quoted("") & _
                            ",OR(RC1<>" & ref & "C1,RC2<>IFERROR(" & ref & "C2+" & delta & ",RC2),RC3<>" & ref & "C3))"
                        label = "IF(" & invalid & "," & Quoted(WARNING) & "," & label & ")"
                    ElseIf rowNo + UBound(labels) > 1000 And code <> 3 Then
                        label = Quoted(WARNING)
                    End If
                    expr = "IF(" & test & "," & label & "," & expr & ")"
                End If
            Next code
        End If
    Next delta
    If earlier <> "" Then expr = "IF(AND(RC90<>" & Quoted("") & ",OR(" & earlier & "))," & Quoted(OVERLAP) & "," & expr & ")"
    RoleFormula = "=IFERROR(" & expr & "," & Quoted(WARNING) & ")"
End Function

Private Sub Tip(ByVal area As Range, ByVal title As String, ByVal hint As String)
    With area.Validation
        .Add Type:=xlValidateInputOnly
        .InputTitle = title
        .InputMessage = hint
        .ShowInput = True
    End With
End Sub

Private Sub Rules(ByVal ws As Worksheet)
    With ws.Range("CL3:CL1000").Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=TYPES
        .InCellDropdown = True
        .InputTitle = "Тип только в первой строке"
        .InputMessage = "УЗИП занимает 3 места, ввод KV — 2, ИБП — 6. Зелёные места свободны, серые заняты. HeatingBOX выберите в начале модуля. Повторное нажатие «Узлы в строках» вернёт к A."
        .ErrorTitle = "Выберите тип узла"
        .ErrorMessage = "Выберите УЗИП, Ввод KV, ИБП или HeatingBOX из списка. В остальных строках узла оставьте CL пустым."
        .ShowInput = True
        .ShowError = True
    End With
    Tip ws.Range("CN3:CN1000"), "Обозначение на схеме", "Укажите обозначение аппарата, например QF1, KV-1, FU1–FU3 или XT1. Для ИБП в строке 4 из 6 укажите имя выходной шины."
    Tip ws.Range("CO3:CO1000"), "Характеристика", "Укажите тип и номинал аппарата. Для KV введите функцию реле, например < U <. Уставку укажите в CR."
    Tip ws.Range("CP3:CP1000"), "Артикул для спецификации", "Укажите артикул аппарата из этой строки. Начальные нули сохранятся. Для HeatingBOX артикул уже есть в основной таблице."
    With ws.Range("CQ3:CQ1000").Validation
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlGreater, Formula1:="0"
        .InputTitle = "Количество или каналы"
        .InputMessage = "Для FU и FV по умолчанию 3 шт. Для HeatingBOX укажите 4 канала в общем кабеле или 1 для отдельных кабелей."
        .ErrorMessage = "Укажите целое число больше нуля. Для HeatingBOX допустимы только 4 и 1."
        .ShowError = True
        .ShowInput = True
    End With
    Tip ws.Range("CR3:CR1000"), "Подпись на схеме", "Для KV укажите уставку. Для клемм ИБП — «На ИБП» или «От ИБП». Для HeatingBOX с общим кабелем введите две подписи на соседних строках или оставьте пустыми для чтения из Q."
End Sub

Private Sub Tint(ByVal area As Range, ByVal expression As String, ByVal fill As Long, ByVal ink As Long)
    Dim rule As FormatCondition
    Set rule = area.FormatConditions.Add(Type:=xlExpression, Formula1:=expression)
    rule.Interior.Color = fill
    rule.Font.Color = ink
    rule.StopIfTrue = True
    rule.SetLastPriority
End Sub

Private Sub Appearance(ByVal ws As Worksheet)
    Dim widths As Variant, i As Long, busy As String, col As Variant
    widths = Array(17, 31, 16, 21, 17, 10, 34)
    For i = 0 To 6
        ws.Columns(90 + i).ColumnWidth = widths(i)
    Next i
    With ws.Range(BLOCK)
        .Font.Name = "Calibri"
        .Font.Size = 9
        .Font.Color = RGB(33, 54, 74)
        .VerticalAlignment = xlCenter
        .WrapText = False
        .ShrinkToFit = True
        .Locked = False
    End With
    With ws.Range("CL2:CR2")
        .Value2 = Headers()
        .Interior.Color = RGB(26, 57, 78)
        .Font.Color = vbWhite
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .Locked = True
    End With
    ws.Range("CL2:CM2").Interior.Color = RGB(0, 100, 103)
    ws.Range("CL3:CL1000").Interior.Color = RGB(222, 243, 237)
    With ws.Range("CM3:CM1000")
        .Locked = True
        .Interior.Color = RGB(235, 242, 247)
        .Font.Bold = True
    End With
    ws.Range("CN3:CP1000,CR3:CR1000").NumberFormat = "@"
    ws.Range("CQ3:CQ1000").HorizontalAlignment = xlCenter
    ws.Range("CN3:CR1000").Interior.Color = RGB(250, 251, 252)
    ' Учитываем аппарат, линию, клемму и канал. Один только режим Y место не занимает.
    busy = "(($E3<>"""")*($E3<>""-"")+($L3<>"""")*($L3<>""-"")"
    For Each col In Array("D", "F", "I", "J", "K", "N", "O", "P", "R", "AJ")
        busy = busy & "+($" & col & "3<>"""")"
    Next col
    busy = busy & "+($AY3=1)+($BL3=1))"
    Tint ws.Range("CQ3:CQ1000"), "=($CL3=""HeatingBOX"")*($CQ3<>4)*($CQ3<>1)*($CQ3<>"""")", RGB(255, 219, 211), RGB(139, 34, 24)
    Tint ws.Range("CL3:CR1000"), "=($CM3=" & Quoted(WARNING) & ")+($CM3=" & Quoted(OVERLAP) & ")+(($CM3<>"""")*(($A3="""")+($B3="""")))", RGB(255, 219, 211), RGB(139, 34, 24)
    Tint ws.Range("CL3:CR1000"), "=($CM3<>"""")*($CL3<>""HeatingBOX"")*(($CL2<>""HeatingBOX"")+($CL3<>""""))*" & busy, RGB(255, 219, 211), RGB(139, 34, 24)
    Tint ws.Range("CL3:CL1000"), "=($CM3="""")*" & busy, RGB(228, 233, 239), RGB(90, 101, 114)
    Tint ws.Range("CL3:CL1000"), "=$CL3<>""""", RGB(0, 100, 103), vbWhite
    Tint ws.Range("CM3:CM1000"), "=$CM3<>""""", RGB(211, 235, 239), RGB(0, 87, 100)
    Tint ws.Range("CN3:CR1000"), "=$CM3<>""""", RGB(255, 244, 215), RGB(22, 49, 74)
End Sub

Private Sub PutFormulas(ByVal ws As Worksheet)
    Dim r As Long
    ' CQ доступна для ручной замены. Количество для прочих узлов задают при необходимости.
    ws.Range("CQ3:CQ1000").FormulaR1C1 = "=IF(RC90=""HeatingBOX"",4,IF(OR(RC90=""УЗИП"",AND(RC90="""",R[-1]C90=""УЗИП"")),3,""""))"
    For r = 3 To 7
        ws.Cells(r, 91).FormulaR1C1 = RoleFormula(r)
    Next r
    ws.Range("CM8:CM995").FormulaR1C1 = RoleFormula(8)
    For r = 996 To 1000
        ws.Cells(r, 91).FormulaR1C1 = RoleFormula(r)
    Next r
    ws.Range("CQ3:CQ1000").Calculate
    ws.Range("CM3:CM1000").Calculate
End Sub

Public Function SX_RowNodesPrepare(ByVal wb As Workbook) As Long
    Dim ws As Worksheet, state As SheetLock, unprotected As Boolean, prevCalc As Long
    Dim events As Boolean, screen As Boolean, editing As Boolean, message As String
    Dim oldWidths(0 To 6) As Double, i As Long
    On Error GoTo failed
    SX_RowNodesPrepare = -1
    If wb Is Nothing Then Fail "Откройте книгу щита v3.12."
    On Error Resume Next
    Set ws = wb.Worksheets(SCHEME)
    On Error GoTo failed
    If ws Is Nothing Then Fail "Нужна книга с листом «Однолинейка»."
    If ws.Range("A2").Value2 <> "Щит" Or ws.Range("R2").Value2 <> "Линия" Then Fail "Проверьте заголовки A и R листа «Однолинейка»."
    If ExistsAlready(ws) Then
        SX_LastMsg = "Поля узлов уже есть. Записи сохранены."
        SX_RowNodesPrepare = 1
        Exit Function
    End If
    If wb.ReadOnly Then Fail "Откройте рабочую копию книги с правом записи."
    RememberLock ws, state
    For i = 0 To 6
        oldWidths(i) = ws.Columns(90 + i).ColumnWidth
    Next i
    screen = Application.ScreenUpdating
    events = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    If prevCalc <> xlCalculationManual Then Application.Calculation = xlCalculationManual
    If state.active Then
        ws.Unprotect Password:="sx"
        unprotected = True
    End If
    editing = True
    Appearance ws
    PutFormulas ws
    Rules ws
    editing = False
    If unprotected Then RestoreLock ws, state
    unprotected = False
    SX_LastMsg = "Выберите тип узла в CL только в первой строке. Подсказки появятся в CM."
    SX_RowNodesPrepare = 1
finish:
    If prevCalc <> 0 Then
        If Application.Calculation <> prevCalc Then Application.Calculation = prevCalc
        Application.EnableEvents = events
        Application.ScreenUpdating = screen
    End If
    Exit Function
failed:
    message = Err.Description & " (" & Erl & ")"
    On Error Resume Next
    If editing Then
        ws.Range(BLOCK).Clear
        For i = 0 To 6
            ws.Columns(90 + i).ColumnWidth = oldWidths(i)
        Next i
    End If
    If unprotected Then
        Err.Clear
        RestoreLock ws, state
        If Err.Number <> 0 Then message = message & " Проверьте защиту листа."
    End If
    SX_LastMsg = message
    SX_RowNodesPrepare = -1
    GoTo finish
End Function

Public Sub SX_RowNodesOpen()
    Dim wb As Workbook, ws As Worksheet, r As Long, back As Boolean, screen As Boolean
    On Error GoTo failed
    screen = Application.ScreenUpdating
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Fail "Откройте книгу щита v3.12."
    If ActiveSheet.Name = SCHEME Then
        r = ActiveCell.Row
        back = ActiveCell.Column >= 90 And ActiveCell.Column <= 96
    End If
    If r < 3 Or r > 1000 Then r = 3
    If SX_RowNodesPrepare(wb) <> 1 Then Fail SX_LastMsg
    Set ws = wb.Worksheets(SCHEME)
    Application.ScreenUpdating = False
    ws.Activate
    If back Then
        ActiveWindow.ScrollColumn = 1
        ws.Cells(r, 1).Select
        SX_LastMsg = "Начало строки " & r & "."
    Else
        ActiveWindow.ScrollColumn = 90
        ws.Cells(r, 90).Select
        SX_LastMsg = "Строка " & r & ". Выберите узел в CL. Для возврата нажмите «Узлы в строках»."
    End If
    Application.ScreenUpdating = screen
    Exit Sub
failed:
    SX_LastMsg = Err.Description
    Application.ScreenUpdating = screen
    If Not SX_Quiet Then MsgBox SX_LastMsg, vbExclamation, "Узлы в строках"
End Sub
