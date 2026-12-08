Attribute VB_Name = "SX_Nodes"
' Только чтение. Никаких промежуточных листов. Номер первой строки остаётся номером строки Excel.
Option Explicit
Option Compare Text

Public Function SX_HBModel(ByVal v As Variant) As Boolean
    Dim s As String
    If IsError(v) Or IsNull(v) Then Exit Function
    s = Replace(Replace(Replace(Replace(UCase$(CStr(v)), " ", ""), "-", ""), "_", ""), vbTab, "")
    SX_HBModel = s Like "*ZCL[68]H230*" Or s Like "*ZCL[68]HT230*" Or s Like "*HEATINGBOX*"
End Function

Private Sub Bad(ByVal r As Long, ByVal msg As String)
    Err.Raise vbObjectError + 359, "SX_NodeRows", "Однолинейка, строка " & r & ". " & msg
End Sub

Private Function ValAt(ByRef a As Variant, ByVal r As Long, ByVal c As Long) As String
    If IsError(a(r, c)) Then Bad r, "В ячейке ошибка Excel. Столбец " & c & "."
    ValAt = Trim$(CStr(a(r, c)))
End Function

Private Function Positive(ByVal s As String, ByVal r As Long) As Long
    Dim n As Double
    If Not IsNumeric(s) Then Bad r, "Введите целое положительное число."
    n = CDbl(s)
    If n < 1 Or n > 1000000 Or n <> Fix(n) Then Bad r, "Введите целое положительное число."
    Positive = CLng(n)
End Function

Private Function Occupied(ByRef a As Variant, ByVal r As Long) As Boolean
    Dim k As Variant, s As String
    For Each k In Array(18, 5, 9, 10, 11, 12, 14, 36, 15, 16, 4, 6)
        s = ValAt(a, r, k)
        If s <> "" And Not ((k = 5 Or k = 12) And s = "-") Then
            Occupied = True
            Exit Function
        End If
    Next k
    Occupied = (ValAt(a, r, 51) = "1" Or ValAt(a, r, 64) = "1")
End Function

Private Function FieldOr(ByRef a As Variant, ByVal r As Long, ByVal c As Long, ByVal fallback As String) As String
    FieldOr = ValAt(a, r, c)
    If FieldOr = "" Then FieldOr = fallback
End Function

Private Sub FillNode(ByRef a As Variant, ByRef dest As Variant, ByVal r As Long, ByVal kind As String)
    Dim j As Long, mode As String, articleRows As Variant
    Select Case kind
        Case "SPD"
            For j = 0 To 1
                dest(r, 4 + j * 2) = ValAt(a, r + j, 92)
                dest(r, 5 + j * 2) = ValAt(a, r + j, 93)
                dest(r, 14 + j) = ValAt(a, r + j, 94)
                dest(r, 21 + j) = Positive(FieldOr(a, r + j, 95, "3"), r + j)
            Next j
        Case "KV"
            dest(r, 4) = ValAt(a, r + 1, 92)
            dest(r, 5) = FieldOr(a, r + 1, 93, "< U <")
            dest(r, 6) = ValAt(a, r + 1, 96)
            dest(r, 7) = ValAt(a, r, 92)
            dest(r, 8) = ValAt(a, r, 93)
            dest(r, 14) = ValAt(a, r + 1, 94)
            dest(r, 15) = ValAt(a, r, 94)
        Case "UPS"
            dest(r, 4) = ValAt(a, r, 92)
            dest(r, 5) = ValAt(a, r, 93)
            dest(r, 6) = ValAt(a, r + 5, 92)
            dest(r, 7) = ValAt(a, r + 5, 93)
            dest(r, 8) = ValAt(a, r + 2, 92)
            dest(r, 9) = FieldOr(a, r + 3, 92, "ИБП")
            dest(r, 10) = ValAt(a, r + 1, 92)
            dest(r, 11) = ValAt(a, r + 4, 92)
            dest(r, 12) = FieldOr(a, r + 1, 96, "На ИБП")
            dest(r, 13) = FieldOr(a, r + 4, 96, "От ИБП")
            articleRows = Array(0, 5, 2, 3, 1, 4)
            For j = 0 To 5
                dest(r, 14 + j) = ValAt(a, r + articleRows(j), 94)
            Next j
        Case "HB"
            If Not SX_HBModel(a(r, 12)) And Not SX_HBModel(a(r, 35)) Then Bad r, "Выберите первую строку модуля HeatingBOX."
            If r > 3 And ValAt(a, r, 34) <> "" Then
                If ValAt(a, r - 1, 1) = dest(r, 1) And ValAt(a, r, 34) = ValAt(a, r - 1, 34) Then Bad r, "Выберите начало модуля HeatingBOX."
            End If
            mode = FieldOr(a, r, 95, "4")
            If mode <> "4" And mode <> "1" Then Bad r, "В CQ укажите 4 или 1 канал на кабель."
            dest(r, 4) = CLng(mode)
            If mode = "4" Then
                dest(r, 5) = ValAt(a, r, 96)
                If r < UBound(a, 1) Then
                    If ValAt(a, r + 1, 1) = dest(r, 1) And ValAt(a, r + 1, 2) = CStr(dest(r, 3) + 1) And _
                        ValAt(a, r, 34) = ValAt(a, r + 1, 34) Then dest(r, 6) = ValAt(a, r + 1, 96)
                End If
            End If
    End Select
End Sub

Public Function SX_NodeRows(ByVal wb As Workbook) As Variant
    Dim ws As Worksheet, a As Variant, dest As Variant, r As Long, k As Long, n As Long
    Dim pn As String, kind As String, pos As Long, page As String, key As String, used As Object
    Dim inputs As Object, ups As Object, loads As Object, pages As String, found As Boolean
    On Error Resume Next
    Set ws = wb.Worksheets("Однолинейка")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    If Application.CountA(ws.Range("CL3:CL1000")) = 0 Then Exit Function
    a = ws.Range("A1:CR1000").Value2
    ReDim dest(3 To 1000, 1 To 22)
    Set used = CreateObject("Scripting.Dictionary")
    Set inputs = CreateObject("Scripting.Dictionary")
    Set ups = CreateObject("Scripting.Dictionary")
    Set loads = CreateObject("Scripting.Dictionary")
    For r = 3 To UBound(a, 1)
        pn = ValAt(a, r, 1)
        page = ValAt(a, r, 3)
        pages = UCase$(pn) & vbTab & page
        If pn <> "" And ValAt(a, r, 2) <> "" Then
            If Occupied(a, r) And Not loads.Exists(pages) Then loads.Add pages, r
        End If
        kind = ValAt(a, r, 90)
        Select Case kind
            Case "": GoTo nextRow
            Case "УЗИП", "SPD": kind = "SPD": n = 3
            Case "Ввод KV", "KV": kind = "KV": n = 2
            Case "ИБП", "UPS": kind = "UPS": n = 6
            Case "HeatingBOX", "HB": kind = "HB": n = 1
            Case Else: Bad r, "Выберите тип узла в CL."
        End Select
        If pn = "" Then Bad r, "Оставьте место в щите на листе «Разбивка_по_щитам»."
        pos = Positive(ValAt(a, r, 2), r)
        If r + n - 1 > UBound(a, 1) Then Bad r, "Недостаточно мест подряд."
        For k = r To r + n - 1
            If ValAt(a, k, 1) <> pn Or ValAt(a, k, 2) <> CStr(pos + k - r) Then Bad k, "Узлу нужны места подряд в том же щите."
            If ValAt(a, k, 3) <> page Then Bad k, "Узел пересекает границу листа."
            key = UCase$(pn) & vbTab & ValAt(a, k, 2)
            If used.Exists(key) Then Bad k, "Место занято другим узлом."
            used.Add key, r
            If kind <> "HB" Then
                If Occupied(a, k) Then Bad k, "Место " & (pos + k - r) & " занято. Оставьте свободные места подряд."
                If k > r And ValAt(a, k, 90) <> "" Then Bad k, "Укажите тип узла в CL только в первой строке."
                If Not ((kind = "SPD" And k = r + 2) Or (kind = "UPS" And k = r + 3)) Then
                    If ValAt(a, k, 92) = "" Then Bad k, "Заполните обозначение в CN."
                End If
            End If
        Next k
        If kind = "KV" Then
            If inputs.Exists(pages) Or ups.Exists(pages) Or loads.Exists(pages) Then Bad r, "Поставьте один ввод KV до нагрузок и ИБП на листе."
            inputs.Add pages, r
        ElseIf kind = "UPS" Then
            If ups.Exists(pages) Then Bad r, "На листе уже есть ИБП."
            ups.Add pages, r
        End If
        dest(r, 1) = pn
        dest(r, 2) = kind
        dest(r, 3) = pos
        FillNode a, dest, r, kind
        found = True
nextRow:
    Next r
    If found Then SX_NodeRows = dest
End Function
