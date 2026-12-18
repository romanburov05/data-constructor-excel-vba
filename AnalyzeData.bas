Attribute VB_Name = "AnalyzeData"
Option Explicit

' МАКРОС АНАЛИЗА И ФОРМАТИРОВАНИЯ ДАННЫХ
Sub AnalyzeDataInCurrentFile()
    Dim wsData As Worksheet, wsSettings As Worksheet
    Dim lastRow As Long, lastCleanRow As Long
    Dim deleteCol As Integer, mergeCol As Integer, splitCol As Integer, cleanCol As Integer
    Dim splitCount As Long, deleteCount As Long, mergeCount As Long, cleanCount As Long

    Set wsSettings = ThisWorkbook.Worksheets(Settings.SHEET_NAME)
    If Not TypeOf ActiveSheet Is Worksheet Then Exit Sub
    Set wsData = ActiveSheet
    If wsData Is wsSettings Then
        MsgBox "Перед запуском анализа откройте лист с данными.", vbExclamation
        Exit Sub
    End If

    If Not ReadAnalysisColumn(wsSettings.Range(Settings.ANALYZE_DELETE_COLUMN), deleteCol) Then Exit Sub
    If Not ReadAnalysisColumn(wsSettings.Range(Settings.ANALYZE_MERGE_COLUMN), mergeCol) Then Exit Sub
    If Not ReadAnalysisColumn(wsSettings.Range(Settings.ANALYZE_SPLIT_COLUMN), splitCol) Then Exit Sub
    If Not ReadAnalysisColumn(wsSettings.Range(Settings.ANALYZE_CLEAN_COLUMN), cleanCol) Then Exit Sub

    If Not ShowSettingsConfirmation(cleanCol, splitCol, deleteCol, mergeCol) Then Exit Sub

    ' ОТКЛЮЧАЕМ РЕСУРСОЕМКИЕ ФУНКЦИИ EXCEL
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ' Устанавливаем обработку ошибок
    On Error GoTo ErrorHandler
    
    ' Границу операций со строками по-прежнему определяет столбец A.
    lastRow = wsData.Cells(wsData.Rows.Count, 1).End(xlUp).Row

    ' Убираем примечания до разбивки, чтобы номера внутри скобок не создавали новые строки.
    If cleanCol > 0 Then
        lastCleanRow = wsData.Cells(wsData.Rows.Count, cleanCol).End(xlUp).Row
        cleanCount = CleanParentheses(wsData, cleanCol, lastCleanRow)
    End If

    If splitCol > 0 Then
        splitCount = SplitCellContent(wsData, splitCol, lastRow)
        lastRow = lastRow + splitCount
    End If

    If deleteCol > 0 Then
        deleteCount = DeleteEmptyRows(wsData, deleteCol, lastRow)
        lastRow = lastRow - deleteCount
    End If

    If mergeCol > 0 Then
        mergeCount = MergeDuplicateRows(wsData, mergeCol, lastRow)
    End If

    ' ВЫЗОВ ФУНКЦИИ ФОРМАТИРОВАНИЯ
    ApplyStandardFormatting wsData, lastRow
    
    ' ФИНАЛЬНЫЙ ОТЧЕТ
    Dim finalMessage As String
    finalMessage = "Анализ данных завершен успешно!" & vbCrLf & vbCrLf
    
    If cleanCol > 0 Then
        finalMessage = finalMessage & "Ячеек очищено от скобок и их содержимого: " & cleanCount & vbCrLf
    End If

    If splitCount > 0 Then
        finalMessage = finalMessage & "Разбито содержимое ячеек на отдельные строки: " & splitCount & vbCrLf
    End If
    
    If deleteCount > 0 Then
        finalMessage = finalMessage & "Удалены строки с пустыми значениями: " & deleteCount & vbCrLf
    End If
    
    If mergeCount > 0 Then
        finalMessage = finalMessage & "Объединены строки с дублирующими значениями: " & mergeCount & vbCrLf
    End If
    
    ' ИНФОРМАЦИЯ О ФОРМАТИРОВАНИИ
    finalMessage = finalMessage & "Применено стандартное форматирование ко всем данным" & vbCrLf
    
    If cleanCount = 0 And splitCount = 0 And deleteCount = 0 And mergeCount = 0 Then
        finalMessage = finalMessage & "Изменений не обнаружено."
    End If
    
    MsgBox finalMessage, vbInformation

Cleanup:
    ' ВОССТАНАВЛИВАЕМ НАСТРОЙКИ EXCEL И ОЧИЩАЕМ ПАМЯТЬ
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.CutCopyMode = False
    
    ' ОЧИСТКА ОБЪЕКТОВ
    Set wsData = Nothing
    Set wsSettings = Nothing
    Exit Sub

ErrorHandler:
    MsgBox "Произошла ошибка: " & Err.Description & vbCrLf & _
           "Номер ошибки: " & Err.Number, vbExclamation
    Resume Cleanup
End Sub

' Пустая настройка и "Нет" отключают операцию. Неверный адрес останавливает весь анализ.
Private Function ReadAnalysisColumn(ByVal settingCell As Range, ByRef columnNumber As Integer) As Boolean
    Dim columnRef As String
    columnRef = Trim$(CStr(settingCell.Value2))

    If columnRef = "" Or UCase$(columnRef) = Settings.VALUE_NO Then
        columnNumber = 0
    Else
        columnNumber = ColumnLetterToNumber(columnRef)
        If columnNumber = 0 Then
            MsgBox "В ячейке " & settingCell.Address(False, False) & _
                   " укажите номер столбца, его обозначение латинскими буквами или «Нет».", vbExclamation
            Exit Function
        End If
    End If
    ReadAnalysisColumn = True
End Function

Private Function ColumnCaption(ByVal columnNumber As Integer) As String
    If columnNumber = 0 Then
        ColumnCaption = "Нет"
    Else
        ColumnCaption = GetColumnLetter(columnNumber) & " (" & columnNumber & ")"
    End If
End Function

Private Function ShowSettingsConfirmation(ByVal cleanCol As Integer, ByVal splitCol As Integer, _
                                          ByVal deleteCol As Integer, ByVal mergeCol As Integer) As Boolean
    Dim message As String
    message = "Проверьте настройки анализа данных:" & vbCrLf & vbCrLf & _
              "- Удалить скобки и их содержимое: " & ColumnCaption(cleanCol) & vbCrLf & _
              "- Разбить содержимое ячеек на отдельные строки: " & ColumnCaption(splitCol) & vbCrLf & _
              "- Удалить строки с пустыми значениями: " & ColumnCaption(deleteCol) & vbCrLf & _
              "- Объединить строки с дублирующими значениями: " & ColumnCaption(mergeCol) & vbCrLf & _
              vbCrLf & "Запустить анализ с указанными настройками?"

    ShowSettingsConfirmation = (MsgBox(message, vbQuestion + vbYesNo, "Подтверждение настроек анализа") = vbYes)
End Function

Private Function CleanParentheses(ByVal ws As Worksheet, ByVal col As Integer, ByVal lastRow As Long) As Long
    Dim values As Variant, rowIndex As Long
    Dim original As String, cleaned As String
    Dim cell As Range

    If lastRow < 2 Then Exit Function
    ' Читаем вместе с заголовком, чтобы даже для одной записи получить двумерный массив.
    values = ws.Range(ws.Cells(1, col), ws.Cells(lastRow, col)).Value2
    For rowIndex = 2 To lastRow
        If VarType(values(rowIndex, 1)) = vbString Then
            original = values(rowIndex, 1)
            cleaned = RemoveParenthesizedText(original)
            If cleaned <> original Then
                Set cell = ws.Cells(rowIndex, col)
                If Not cell.HasFormula Then
                    If Len(cleaned) = 0 Then
                        cell.ClearContents
                    Else
                        ' Сохраняем текст, в том числе ведущие нули и знак равенства.
                        cell.Value2 = "'" & cleaned
                    End If
                    CleanParentheses = CleanParentheses + 1
                End If
            End If
        End If
    Next rowIndex
End Function

' Копируем текст вне полных пар скобок. Незакрытую группу оставляем целиком.
Private Function RemoveParenthesizedText(ByVal text As String) As String
    Dim i As Long, depth As Long, groupStart As Long, copyFrom As Long
    Dim result As String

    RemoveParenthesizedText = text
    If InStr(text, "(") = 0 Then Exit Function

    copyFrom = 1
    For i = 1 To Len(text)
        Select Case Mid$(text, i, 1)
            Case "("
                If depth = 0 Then groupStart = i
                depth = depth + 1
            Case ")"
                If depth > 0 Then
                    depth = depth - 1
                    If depth = 0 Then
                        result = result & Mid$(text, copyFrom, groupStart - copyFrom)
                        copyFrom = i + 1
                    End If
                End If
        End Select
    Next i

    If copyFrom = 1 Then Exit Function
    result = Trim$(result & Mid$(text, copyFrom))
    Do While InStr(result, "  ") > 0
        result = Replace(result, "  ", " ")
    Loop
    RemoveParenthesizedText = result
End Function

' Функция для проверки, содержит ли строка несколько децимальных номеров
Function ContainsMultipleDecimals(text As String, regEx As Object) As Boolean
    Dim localRegEx As Object
    Dim matches As Object
    
    ' Используем переданный объект или создаем временный
    If regEx Is Nothing Then
        Set localRegEx = CreateRegExp(Settings.SPLIT_NUMBER_PATTERN, True)
        Set matches = localRegEx.Execute(ProcessLineBreaks(text))
        Set localRegEx = Nothing ' ВАЖНО: очищаем временный объект
    Else
        Set matches = regEx.Execute(ProcessLineBreaks(text))
    End If
    
    ContainsMultipleDecimals = (matches.count > 1)
    Set matches = Nothing
End Function

' Функция для разбивки строки с несколькими децимальными номерами
Function SplitMultipleDecimals(text As String, regEx As Object) As String()
    Dim results() As String
    Dim tempText As String
    Dim i As Long, count As Long
    Dim matches As Object
    Dim match As Object
    Dim processedText As String
    
    ' Обрабатываем переносы строк
    processedText = ProcessLineBreaks(text)
    tempText = processedText
    
    ' Проверяем, передан ли объект regEx
    If regEx Is Nothing Then
        Set regEx = CreateRegExp(Settings.SPLIT_NUMBER_PATTERN, True)
    End If
    
    ' Выполняем поиск
    Set matches = regEx.Execute(processedText)
    count = matches.count
    
    ' Обрабатываем результаты
    If count = 0 Then
        ' Если совпадений нет, возвращаем оригинальный текст
        ReDim results(0)
        results(0) = text
    ElseIf count = 1 Then
        ' Если одно совпадение, возвращаем оригинальный текст
        ReDim results(0)
        results(0) = text
    Else
        ' Если несколько совпадений, разбиваем на части
        ReDim results(count - 1)
        
        For i = 0 To count - 1
            Set match = matches(i)
            
            If i = 0 Then
                ' Первое совпадение
                If count > 1 Then
                    Dim nextMatchPos As Long
                    nextMatchPos = matches(i + 1).FirstIndex
                    results(i) = Trim(Left(tempText, nextMatchPos))
                    tempText = Mid(tempText, nextMatchPos + 1)
                Else
                    results(i) = Trim(tempText)
                End If
            ElseIf i = count - 1 Then
                ' Последнее совпадение - берем весь оставшийся текст
                results(i) = Trim(tempText)
            Else
                ' Промежуточные совпадения
                nextMatchPos = matches(i + 1).FirstIndex - matches(i).FirstIndex
                results(i) = Trim(Left(tempText, nextMatchPos))
                tempText = Mid(tempText, nextMatchPos + 1)
            End If
        Next i
    End If
    
    ' Очищаем объекты
    Set matches = Nothing
    SplitMultipleDecimals = results
End Function

' Функция для разбивки содержимого ячеек на отдельные строки
Function SplitCellContent(ws As Worksheet, ByVal col As Integer, lastRow As Long) As Long
    Dim i As Long, j As Long, k As Long
    Dim cellValue As String
    Dim lines() As String
    Dim linesCount As Long
    Dim splitCount As Long
    Dim lastCol As Long
    Dim originalData() As Variant
    Dim regEx As Object
    
    ' СОЗДАЕМ REGEX ОДИН РАЗ И КЭШИРУЕМ
    Set regEx = CreateRegExp(Settings.SPLIT_NUMBER_PATTERN, True)
    
    splitCount = 0
    lastCol = ws.Cells(1, ws.Columns.count).End(xlToLeft).column
    
    ' Обрабатываем строки с конца чтобы не сбивать нумерацию
    For i = lastRow To 2 Step -1
        cellValue = CStr(ws.Cells(i, col).value)
        
        ' ПРЕОБРАЗУЕМ ПЕРЕНОСЫ СТРОК В РАЗДЕЛИТЕЛЬ ДЛЯ ОБРАБОТКИ
        ' Заменяем переносы строк на специальный маркер
        cellValue = Replace(cellValue, Chr(10), " ")
        cellValue = Replace(cellValue, Chr(13), " ")
        cellValue = Replace(cellValue, vbCrLf, " ")
        cellValue = Replace(cellValue, vbLf, " ")
        
        ' Проверяем, содержит ли ячейка несколько значений
        If ContainsMultipleDecimals(cellValue, regEx) Then
            ' Разбиваем содержимое на строки
            lines = SplitMultipleDecimals(cellValue, regEx)
            linesCount = UBound(lines) + 1
            
            If linesCount > 1 Then
                ' УВЕЛИЧИВАЕМ СЧЕТЧИК РАЗБИТЫХ СТРОК
                splitCount = splitCount + (linesCount - 1)
                
                ' СОХРАНЯЕМ ДАННЫЕ ОРИГИНАЛЬНОЙ СТРОКИ ПЕРЕД УДАЛЕНИЕМ
                ReDim originalData(1 To lastCol)
                For k = 1 To lastCol
                    originalData(k) = ws.Cells(i, k).value
                Next k
                
                ' Удаляем оригинальную строку
                ws.Rows(i).Delete
                
                ' Вставляем новые строки с разбитыми значениями
                For j = linesCount - 1 To 0 Step -1
                    ws.Rows(i).Insert Shift:=xlDown
                    
                    ' Заполняем данные новой строки
                    For k = 1 To lastCol
                        If k = col Then
                            ' В целевом столбце вставляем разбитое значение
                            ' Убираем временные маркеры разделения
                            Dim cleanValue As String
                            cleanValue = Trim(lines(j))
                            cleanValue = Replace(cleanValue, " |SPLIT| ", " ")
                            ws.Cells(i, k).value = cleanValue
                        Else
                            ' В остальных столбцах используем сохраненные данные
                            ws.Cells(i, k).value = originalData(k)
                        End If
                    Next k
                Next j
            End If
        End If
    Next i
    
    ' ОЧИСТКА ПАМЯТИ
    Set regEx = Nothing
    Erase originalData
    Erase lines
    
    SplitCellContent = splitCount
End Function

' Функция для обработки данных с переносами строк
Function ProcessLineBreaks(text As String) As String
    ' Заменяем различные виды переносов строк на унифицированный разделитель
    Dim result As String
    result = text
    result = Replace(result, Chr(10), " ")   ' LF
    result = Replace(result, Chr(13), " ")   ' CR
    result = Replace(result, vbCrLf, " ")    ' CR+LF
    result = Replace(result, vbLf, " ")      ' Line feed
    result = Replace(result, vbCr, " ")      ' Carriage return
    
    ' Убираем множественные пробелы
    result = Application.WorksheetFunction.Trim(result)
    
    ProcessLineBreaks = result
End Function

' Функция для удаления строк с пустыми значениями (оптимизированная)
Function DeleteEmptyRows(ws As Worksheet, ByVal col As Integer, lastRow As Long) As Long
    Dim i As Long
    Dim rngToDelete As Range
    Dim cellValue As String
    Dim deleteCount As Long
    
    deleteCount = 0
    
    ' Используем Union для эффективного удаления
    For i = lastRow To 2 Step -1
        cellValue = CStr(ws.Cells(i, col).value)
        If IsEmpty(ws.Cells(i, col).value) Or Trim(cellValue) = "" Then
            deleteCount = deleteCount + 1
            If rngToDelete Is Nothing Then
                Set rngToDelete = ws.Rows(i)
            Else
                Set rngToDelete = Union(rngToDelete, ws.Rows(i))
            End If
        End If
    Next i
    
    ' Удаляем все строки за одну операцию
    If Not rngToDelete Is Nothing Then
        rngToDelete.Delete
    End If
    
    Set rngToDelete = Nothing
    DeleteEmptyRows = deleteCount
End Function

' Функция для объединения строк с дублями (оптимизированная)
Function MergeDuplicateRows(ws As Worksheet, ByVal col As Integer, lastRow As Long) As Long
    Dim dict As Object
    Dim i As Long, j As Long
    Dim key As String
    Dim lastCol As Long
    Dim rowsToDelete As Range
    Dim cellValue As String
    Dim mergeCount As Long
    
    Set dict = CreateObject("Scripting.Dictionary")
    lastCol = ws.Cells(1, ws.Columns.count).End(xlToLeft).column
    mergeCount = 0
    
    ' Собираем информацию о дублях и объединяем данные
    For i = 2 To lastRow
        cellValue = CStr(ws.Cells(i, col).value)
        If Not IsEmpty(ws.Cells(i, col).value) And Trim(cellValue) <> "" Then
            key = cellValue
            
            If dict.Exists(key) Then
                Dim originalRow As Long
                originalRow = dict(key)
                
                ' Объединяем данные из всех столбцов
                For j = 1 To lastCol
                    If IsEmpty(ws.Cells(originalRow, j).value) Or Trim(CStr(ws.Cells(originalRow, j).value)) = "" Then
                        If Not IsEmpty(ws.Cells(i, j).value) And Trim(CStr(ws.Cells(i, j).value)) <> "" Then
                            ws.Cells(originalRow, j).value = ws.Cells(i, j).value
                        End If
                    End If
                Next j
                
                ' УВЕЛИЧИВАЕМ СЧЕТЧИК ОБЪЕДИНЕННЫХ СТРОК
                mergeCount = mergeCount + 1
                
                ' Добавляем строку в диапазон для удаления
                If rowsToDelete Is Nothing Then
                    Set rowsToDelete = ws.Rows(i)
                Else
                    Set rowsToDelete = Union(rowsToDelete, ws.Rows(i))
                End If
            Else
                dict.Add key, i
            End If
        End If
    Next i
    
    ' Удаляем все дубли за одну операцию
    If Not rowsToDelete Is Nothing Then
        rowsToDelete.Delete
    End If
    
    ' ОЧИСТКА ПАМЯТИ
    Set dict = Nothing
    Set rowsToDelete = Nothing
    
    MergeDuplicateRows = mergeCount
End Function
