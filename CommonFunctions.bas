Attribute VB_Name = "CommonFunctions"
Option Explicit

Private Const MAX_EXCEL_COLUMN As Long = 16384

Public Function CreateRegExp(ByVal pattern As String, Optional ByVal ignoreCase As Boolean = False) As Object
    Dim expression As Object
    Set expression = CreateObject("VBScript.RegExp")
    expression.Global = True
    expression.IgnoreCase = ignoreCase
    expression.Pattern = pattern
    Set CreateRegExp = expression
End Function

' Принимает обозначения от A до XFD или номера от 1 до 16384.
' Возвращает 0 для неверного значения, не округляя дробные номера.
Public Function ColumnLetterToNumber(ByVal columnRef As String) As Integer
    Dim columnNum As Long
    Dim i As Long
    Dim letter As String

    columnRef = UCase$(Trim$(columnRef))
    If Len(columnRef) = 0 Then Exit Function

    If columnRef Like "*[!0-9]*" Then
        For i = 1 To Len(columnRef)
            letter = Mid$(columnRef, i, 1)
            If letter < "A" Or letter > "Z" Then Exit Function
            columnNum = columnNum * 26 + Asc(letter) - Asc("A") + 1
            If columnNum > MAX_EXCEL_COLUMN Then Exit Function
        Next i
    Else
        For i = 1 To Len(columnRef)
            columnNum = columnNum * 10 + Asc(Mid$(columnRef, i, 1)) - Asc("0")
            If columnNum > MAX_EXCEL_COLUMN Then Exit Function
        Next i
    End If

    ColumnLetterToNumber = columnNum
End Function

' Буквенное обозначение столбца для сообщений.
Public Function GetColumnName(ByVal columnRef As String) As String
    Dim columnNum As Integer

    columnNum = ColumnLetterToNumber(columnRef)
    If columnNum = 0 Then
        GetColumnName = UCase$(Trim$(columnRef))
    Else
        GetColumnName = GetColumnLetter(columnNum)
    End If
End Function

Public Function GetColumnLetter(ByVal columnNumber As Integer) As String
    Dim remainder As Integer

    If columnNumber < 1 Or columnNumber > MAX_EXCEL_COLUMN Then
        GetColumnLetter = CStr(columnNumber)
        Exit Function
    End If

    Do While columnNumber > 0
        remainder = (columnNumber - 1) Mod 26
        GetColumnLetter = Chr$(Asc("A") + remainder) & GetColumnLetter
        columnNumber = (columnNumber - 1) \ 26
    Loop
End Function

' Проверка доступа к исходному файлу с блокировкой чтения.
Public Function IsFileAvailable(ByVal filePath As String) As Boolean
    Dim fileNumber As Integer
    Dim errorDescription As String

    On Error GoTo FileError
    fileNumber = FreeFile()
    Open filePath For Input Lock Read As #fileNumber
    Close #fileNumber
    IsFileAvailable = True
    Exit Function

FileError:
    Select Case Err.Number
        Case 70
            errorDescription = "Файл открыт другим пользователем или программой"
        Case 75
            errorDescription = "Ошибка доступа к файлу"
        Case 76
            errorDescription = "Путь не найден"
        Case Else
            errorDescription = "Ошибка " & Err.Number & ": " & Err.Description
    End Select
    Debug.Print "Файл недоступен: " & errorDescription
End Function

' Форматирование со второй строки. Ширину и начертание меняют только
' те макросы, для которых это предусмотрено.
Public Sub ApplyStandardFormatting(ByVal ws As Worksheet, ByVal lastRow As Long, _
                                   Optional ByVal setColumnWidth As Boolean = False, _
                                   Optional ByVal resetFont As Boolean = False)
    If lastRow < 2 Then Exit Sub

    With ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, ws.Columns.Count))
        .ClearFormats
        .Font.Name = "Arial"
        .Font.Size = 10
        If resetFont Then
            .Font.Bold = False
            .Font.Color = RGB(0, 0, 0)
        End If
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .WrapText = False
        .Borders.LineStyle = xlNone
        .Interior.Color = xlNone
        .RowHeight = 15
    End With

    If setColumnWidth Then ws.Columns.ColumnWidth = 30
End Sub
