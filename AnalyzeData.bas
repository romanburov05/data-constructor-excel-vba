Attribute VB_Name = "AnalyzeData"
' МАКРОС АНАЛИЗА И ФОРМАТИРОВАНИЯ ДАННЫХ
Sub AnalyzeDataInCurrentFile()
    Dim wsData As Worksheet, wsSettings As Worksheet
    Dim lastRow As Long
    Dim deleteCol As Variant, mergeCol As Variant, splitCol As Variant
    Dim splitCount As Long, deleteCount As Long, mergeCount As Long
    
    ' Настройки из листа "Настройки"
    Set wsSettings = ThisWorkbook.Sheets("Настройки")
    
    ' Получаем настройки анализа данных
    deleteCol = wsSettings.Range("B24").value
    mergeCol = wsSettings.Range("B25").value
    splitCol = wsSettings.Range("B26").value
    
    ' Преобразуем "нет" в Empty
    If LCase(Trim(deleteCol)) = "нет" Then deleteCol = Empty
    If LCase(Trim(mergeCol)) = "нет" Then mergeCol = Empty
    If LCase(Trim(splitCol)) = "нет" Then splitCol = Empty
    
    ' Преобразуем буквенные обозначения столбцов в числовые
    If Not IsEmpty(deleteCol) Then deleteCol = ColumnLetterToNumber(CStr(deleteCol))
    If Not IsEmpty(mergeCol) Then mergeCol = ColumnLetterToNumber(CStr(mergeCol))
    If Not IsEmpty(splitCol) Then splitCol = ColumnLetterToNumber(CStr(splitCol))
    
    ' Проверяем корректность столбцов
    If Not IsEmpty(deleteCol) And deleteCol = 0 Then
        MsgBox "Ошибка: Неверно указан столбец для удаления пустых строк", vbExclamation
        Exit Sub
    End If
    
    If Not IsEmpty(mergeCol) And mergeCol = 0 Then
        MsgBox "Ошибка: Неверно указан столбец для объединения дубликатов", vbExclamation
        Exit Sub
    End If
    
    If Not IsEmpty(splitCol) And splitCol = 0 Then
        MsgBox "Ошибка: Неверно указан столбец для разбивки содержимого", vbExclamation
        Exit Sub
    End If
    
    ' ПОКАЗЫВАЕМ МОДАЛЬНОЕ ОКНО ПОДТВЕРЖДЕНИЯ С НАСТРОЙКАМИ
    Dim originalSplitCol As String: originalSplitCol = Trim(wsSettings.Range("B26").value)
    Dim originalDeleteCol As String: originalDeleteCol = Trim(wsSettings.Range("B24").value)
    Dim originalMergeCol As String: originalMergeCol = Trim(wsSettings.Range("B25").value)
    
    If Not ShowSettingsConfirmation(originalSplitCol, originalDeleteCol, originalMergeCol, splitCol, deleteCol, mergeCol) Then
    Exit Sub
    End If
    
    ' ОТКЛЮЧАЕМ РЕСУРСОЕМКИЕ ФУНКЦИИ EXCEL
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ' Устанавливаем обработку ошибок
    On Error GoTo ErrorHandler
    
    ' Определяем лист с данными (предполагаем, что это активный лист)
    Set wsData = ActiveSheet
    
    ' Находим последнюю строку с данными
    lastRow = wsData.Cells(wsData.Rows.count, 1).End(xlUp).Row
    
    ' Инициализируем счетчики
    splitCount = 0
    deleteCount = 0
    mergeCount = 0
    
    ' Применяем действия в правильном порядке
    If Not IsEmpty(splitCol) Then
        splitCount = SplitCellContent(wsData, splitCol, lastRow)
        lastRow = wsData.Cells(wsData.Rows.count, 1).End(xlUp).Row
    End If
    
    If Not IsEmpty(deleteCol) Then
        deleteCount = DeleteEmptyRows(wsData, deleteCol, lastRow)
        lastRow = wsData.Cells(wsData.Rows.count, 1).End(xlUp).Row
    End If
    
    If Not IsEmpty(mergeCol) Then
        mergeCount = MergeDuplicateRows(wsData, mergeCol, lastRow)
    End If
    
    ' ВЫЗОВ ФУНКЦИИ ФОРМАТИРОВАНИЯ
    ApplyStandardFormatting wsData, lastRow
    
    ' ФИНАЛЬНЫЙ ОТЧЕТ
    Dim finalMessage As String
    finalMessage = "Анализ данных завершен успешно!" & vbCrLf & vbCrLf
    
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
    
    If splitCount = 0 And deleteCount = 0 And mergeCount = 0 Then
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

' Функция преобразования буквы столбца в номер
Function ColumnLetterToNumber(columnRef As String) As Integer
    Dim columnNum As Integer
    Dim i As Integer
    Dim char As String
    
    On Error GoTo ErrorHandler
    
    ' Убираем пробелы и переводим в верхний регистр
    columnRef = UCase(Trim(columnRef))
    
    ' Если указано "нет", возвращаем 0
    If LCase(columnRef) = "нет" Then
        ColumnLetterToNumber = 0
        Exit Function
    End If
    
    ' Если указано число, просто возвращаем его
    If IsNumeric(columnRef) Then
        columnNum = CInt(columnRef)
        ' Проверяем, что номер столбца в допустимом диапазоне
        If columnNum >= 1 And columnNum <= 16384 Then
            ColumnLetterToNumber = columnNum
        Else
            ColumnLetterToNumber = 0
        End If
        Exit Function
    End If
    
    ' Если указаны буквы, преобразуем в число
    columnNum = 0
    For i = 1 To Len(columnRef)
        char = Mid(columnRef, i, 1)
        ' Проверяем, что символ является буквой
        If char < "A" Or char > "Z" Then
            ColumnLetterToNumber = 0
            Exit Function
        End If
        columnNum = columnNum * 26 + (Asc(char) - Asc("A") + 1)
    Next i
    
    ' Проверяем, что номер столбца в допустимом диапазоне
    If columnNum >= 1 And columnNum <= 16384 Then
        ColumnLetterToNumber = columnNum
    Else
        ColumnLetterToNumber = 0
    End If
    
    Exit Function
    
ErrorHandler:
    ColumnLetterToNumber = 0
End Function

' Функция для получения имени столбца (для сообщений)
Function GetColumnName(columnRef As String) As String
    Dim columnNum As Integer
    
    ' Если указаны буквы, возвращаем как есть
    If Not IsNumeric(columnRef) Then
        GetColumnName = UCase(Trim(columnRef))
    Else
        ' Если указано число, пытаемся преобразовать в буквы
        columnNum = CInt(columnRef)
        GetColumnName = GetColumnLetter(columnNum)
    End If
End Function

' Функция преобразования номера столбца в буквы
Function GetColumnLetter(columnNumber As Integer) As String
    Dim columnLetter As String
    Dim remainder As Integer
    
    If columnNumber < 1 Or columnNumber > 16384 Then
        GetColumnLetter = CStr(columnNumber)
        Exit Function
    End If
    
    columnLetter = ""
    While columnNumber > 0
        remainder = (columnNumber - 1) Mod 26
        columnLetter = Chr(65 + remainder) & columnLetter
        columnNumber = (columnNumber - remainder - 1) \ 26
    Wend
    
    GetColumnLetter = columnLetter
End Function

' Функция для показа модального окна с настройками
Function ShowSettingsConfirmation(originalSplitCol As String, originalDeleteCol As String, originalMergeCol As String, _
                                 splitCol As Variant, deleteCol As Variant, mergeCol As Variant) As Boolean
    Dim message As String
    Dim response As VbMsgBoxResult
    
    ' Формируем сообщение с текущими настройками
    message = "Проверьте настройки анализа данных:" & vbCrLf & vbCrLf
    
    ' Разбивка содержимого ячеек
    If Not IsEmpty(splitCol) Then
        message = message & "- Разбить содержимое ячеек на отдельные строки: " & originalSplitCol & vbCrLf
    Else
        message = message & "- Разбить содержимое ячеек на отдельные строки: нет" & vbCrLf
    End If
    
    ' Удаление пустых строк
    If Not IsEmpty(deleteCol) Then
        message = message & "- Удалить строки с пустыми значениями в ячейках: " & originalDeleteCol & vbCrLf
    Else
        message = message & "- Удалить строки с пустыми значениями в ячейках: нет" & vbCrLf
    End If
    
    ' Объединение дублирующихся строк
    If Not IsEmpty(mergeCol) Then
        message = message & "- Объединить строки с дублирующими значениями: " & originalMergeCol & vbCrLf
    Else
        message = message & "- Объединить строки с дублирующими значениями: нет" & vbCrLf
    End If
    
    message = message & vbCrLf & "Запустить анализ с указанными настройками?"
    
    ' Показываем модальное окно с кнопками Да/Нет
    response = MsgBox(message, vbQuestion + vbYesNo + vbDefaultButton1, "Подтверждение настроек анализа")
    
    ' Возвращаем True если пользователь нажал "Да"
    ShowSettingsConfirmation = (response = vbYes)
End Function

' Функция для проверки, содержит ли строка несколько децимальных номеров
Function ContainsMultipleDecimals(text As String, regEx As Object) As Boolean
    Dim localRegEx As Object
    Dim matches As Object
    
    ' Используем переданный объект или создаем временный
    If regEx Is Nothing Then
        Set localRegEx = CreateObject("VBScript.RegExp")
        With localRegEx
            .Global = True
            .IgnoreCase = True
            .pattern = "[А-Яа-яA-Za-z0-9]+\.[0-9]+\.[0-9]+(-[0-9]{1,3})?"
        End With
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
        Set regEx = CreateObject("VBScript.RegExp")
        With regEx
            .Global = True
            .IgnoreCase = True
            .pattern = "[А-Яа-яA-Za-z0-9]+\.[0-9]+\.[0-9]+(-[0-9]{1,3})?"
        End With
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
Function SplitCellContent(ws As Worksheet, col As Variant, lastRow As Long) As Long
    Dim i As Long, j As Long, k As Long
    Dim cellValue As String
    Dim lines() As String
    Dim linesCount As Long
    Dim splitCount As Long
    Dim lastCol As Long
    Dim originalData() As Variant
    Dim regEx As Object
    
    ' СОЗДАЕМ REGEX ОДИН РАЗ И КЭШИРУЕМ
    Set regEx = CreateObject("VBScript.RegExp")
    With regEx
        .Global = True
        .IgnoreCase = True
        .pattern = "[А-Яа-яA-Za-z0-9]+\.[0-9]+\.[0-9]+(-[0-9]{1,3})?"
    End With
    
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
    result = Replace(result, Chr(10), " |SPLIT| ")   ' LF
    result = Replace(result, Chr(13), " |SPLIT| ")   ' CR
    result = Replace(result, vbCrLf, " |SPLIT| ")    ' CR+LF
    result = Replace(result, vbLf, " |SPLIT| ")      ' Line feed
    result = Replace(result, vbCr, " |SPLIT| ")      ' Carriage return
    
    ' Убираем множественные пробелы
    result = Application.WorksheetFunction.Trim(result)
    
    ProcessLineBreaks = result
End Function

' Функция для удаления строк с пустыми значениями (оптимизированная)
Function DeleteEmptyRows(ws As Worksheet, col As Variant, lastRow As Long) As Long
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
Function MergeDuplicateRows(ws As Worksheet, col As Variant, lastRow As Long) As Long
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

' Функция для применения стандартного форматирования к строкам данных (со 2-й и ниже)
Sub ApplyStandardFormatting(ws As Worksheet, lastRow As Long)
    Dim dataRange As Range
    
    ' Проверяем, есть ли данные для форматирования
    If lastRow < 2 Then Exit Sub
    
    ' Определяем диапазон: все столбцы, строки со 2-й до lastRow
    Set dataRange = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, ws.Columns.count))
    
    ' Сбрасываем всё форматирование (шрифты, заливки, границы и т.п.)
    dataRange.ClearFormats
    
    ' Применяем стандартное форматирование
    With dataRange
        .Font.Name = "Arial"           ' Шрифт
        .Font.Size = 10                ' Размер шрифта
        .HorizontalAlignment = xlLeft  ' Выравнивание по левому краю
        .VerticalAlignment = xlCenter  ' Выравнивание по центру по вертикали
        .WrapText = False              ' Перенос текста отключён
        .Borders.LineStyle = xlNone    ' Нет границ
        .Interior.Color = xlNone       ' Нет заливки
        .RowHeight = 15
    End With
    
    ' Можно добавить другие параметры по желанию:
    ' .Columns.AutoFit                 ' Автоподбор ширины столбцов
    ' .Rows.AutoFit                    ' Автоподбор высоты строк
End Sub

