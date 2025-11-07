Attribute VB_Name = "CompareData"
' МАКРОС СРАВНЕНИЯ ДАННЫХ
Sub CompareDataInCurrentFile()
    Dim wsData As Worksheet, wsSettings As Worksheet
    Dim lastRow1 As Long, lastRow2 As Long, i As Long, j As Long
    Dim compareCols As String, partialMatch As String
    Dim deleteNonMatching As String, highlightMatching As String
    Dim col1 As Integer, col2 As Integer
    Dim dataArray1() As Variant, dataArray2() As Variant
    Dim matchCount As Long
    Dim dict As Object
    Dim matchedRows1 As Object, matchedRows2 As Object
    Dim newData1() As Variant, newData2() As Variant
    Dim newIndex As Long
    
    ' Настройки из листа "Настройки"
    Set wsSettings = ThisWorkbook.Sheets("Настройки")
    
    ' Получаем настройки из указанных строк
    compareCols = Trim(wsSettings.Range("B30").value)
    partialMatch = UCase(Trim(wsSettings.Range("B31").value))
    deleteNonMatching = UCase(Trim(wsSettings.Range("B32").value))
    highlightMatching = UCase(Trim(wsSettings.Range("B33").value))
    
    ' Проверяем обязательную настройку - столбцы для сравнения
    If compareCols = "" Then
        MsgBox "Ошибка: Не указаны столбцы для сравнения в строке 30!", vbExclamation
        Exit Sub
    End If
    
    ' Парсим столбцы для сравнения
    Dim colsArray() As String
    colsArray = Split(compareCols, ",")
    
    If UBound(colsArray) <> 1 Then
        MsgBox "Ошибка: Укажите ровно 2 столбца для сравнения через запятую!", vbExclamation
        Exit Sub
    End If
    
    ' Преобразуем обозначения столбцов в числа с поддержкой букв
    col1 = ColumnLetterToNumber(Trim(colsArray(0)))
    col2 = ColumnLetterToNumber(Trim(colsArray(1)))
    
    ' Проверяем корректность столбцов
    If col1 = 0 Then
        MsgBox "Ошибка: Неверно указан первый столбец для сравнения '" & Trim(colsArray(0)) & "'", vbExclamation
        Exit Sub
    End If
    
    If col2 = 0 Then
        MsgBox "Ошибка: Неверно указан второй столбец для сравнения '" & Trim(colsArray(1)) & "'", vbExclamation
        Exit Sub
    End If
    
    ' ПОКАЗЫВАЕМ МОДАЛЬНОЕ ОКНО ПОДТВЕРЖДЕНИЯ С НАСТРОЙКАМИ
    If Not ShowCompareSettingsConfirmation(compareCols, partialMatch, deleteNonMatching, highlightMatching) Then
        Exit Sub
    End If
    
    ' ОТКЛЮЧАЕМ РЕСУРСОЕМКИЕ ФУНКЦИИ EXCEL
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ' Устанавливаем обработку ошибок
    On Error GoTo ErrorHandler
    
    ' Определяем лист с данными
    Set wsData = ActiveSheet
    
    ' Находим последние строки для каждого столбца
    lastRow1 = wsData.Cells(wsData.Rows.count, col1).End(xlUp).Row
    lastRow2 = wsData.Cells(wsData.Rows.count, col2).End(xlUp).Row
    
    ' Проверяем наличие данных
    If lastRow1 < 2 Or lastRow2 < 2 Then
        MsgBox "Ошибка: В одном или обоих столбцах отсутствуют данные для сравнения!", vbExclamation
        GoTo Cleanup
    End If
    
    ' Инициализируем словари
    Set dict = CreateObject("Scripting.Dictionary")
    Set matchedRows1 = CreateObject("Scripting.Dictionary")
    Set matchedRows2 = CreateObject("Scripting.Dictionary")
    
    ' ЗАГРУЖАЕМ ДАННЫЕ В МАССИВЫ
    dataArray1 = wsData.Range(wsData.Cells(2, col1), wsData.Cells(lastRow1, col1)).value
    dataArray2 = wsData.Range(wsData.Cells(2, col2), wsData.Cells(lastRow2, col2)).value
    
    ' СОЗДАЕМ НОВЫЕ МАССИВЫ ДЛЯ ПЕРЕУПОРЯДОЧЕННЫХ ДАННЫХ
    ReDim newData1(1 To lastRow1 + lastRow2, 1 To 1)
    ReDim newData2(1 To lastRow1 + lastRow2, 1 To 1)
    
    newIndex = 1
    matchCount = 0
    
    ' ЗАПОЛНЯЕМ СЛОВАРЬ ДЛЯ СТОЛБЦА 2 (для быстрого поиска)
    For i = 1 To UBound(dataArray2, 1)
        If Not IsEmpty(dataArray2(i, 1)) Then
            Dim value2 As String
            value2 = Trim(CStr(dataArray2(i, 1)))
            If value2 <> "" Then
                ' Сохраняем номер строки для каждого значения
                If Not dict.Exists(value2) Then
                    dict.Add value2, New Collection
                End If
                dict(value2).Add i
            End If
        End If
    Next i
    
    ' ПЕРВЫЙ ПРОХОД: НАХОДИМ СОВПАДЕНИЯ И РАСПОЛАГАЕМ ИХ НА ОДНОЙ СТРОКЕ
    For i = 1 To UBound(dataArray1, 1)
        If Not IsEmpty(dataArray1(i, 1)) And Not matchedRows1.Exists(i) Then
            Dim value1 As String
            value1 = Trim(CStr(dataArray1(i, 1)))
            
            If value1 <> "" Then
                Dim foundMatch As Boolean
                foundMatch = False
                Dim matchRow As Long
                matchRow = 0
                
                ' ПОИСК СОВПАДЕНИЙ В ЗАВИСИМОСТИ ОТ РЕЖИМА
                If partialMatch = "ДА" Then
                    ' ЧАСТИЧНОЕ СОВПАДЕНИЕ: ищем вхождение value1 в value2 или value2 в value1
                    Dim key As Variant
                    For Each key In dict.Keys
                        If InStr(1, key, value1, vbTextCompare) > 0 Or _
                           InStr(1, value1, key, vbTextCompare) > 0 Then
                            ' Нашли частичное совпадение
                            If dict(key).count > 0 Then
                                matchRow = dict(key)(1)
                                foundMatch = True
                                
                                ' Удаляем использованное совпадение
                                dict(key).Remove 1
                                If dict(key).count = 0 Then
                                    dict.Remove key
                                End If
                                Exit For
                            End If
                        End If
                    Next key
                Else
                    ' ПОЛНОЕ СОВПАДЕНИЕ
                    If dict.Exists(value1) Then
                        If dict(value1).count > 0 Then
                            matchRow = dict(value1)(1)
                            foundMatch = True
                            
                            ' Удаляем использованное совпадение
                            dict(value1).Remove 1
                            If dict(value1).count = 0 Then
                                dict.Remove value1
                            End If
                        End If
                    End If
                End If
                
                ' ЕСЛИ НАЙДЕНО СОВПАДЕНИЕ - ЗАПИСЫВАЕМ НА ОДНУ СТРОКУ
                If foundMatch Then
                    newData1(newIndex, 1) = dataArray1(i, 1)
                    newData2(newIndex, 1) = dataArray2(matchRow, 1)
                    
                    ' Помечаем строки как обработанные
                    matchedRows1.Add i, True
                    matchedRows2.Add matchRow, True
                    
                    matchCount = matchCount + 1
                    newIndex = newIndex + 1
                End If
            End If
        End If
    Next i
    
    ' ВТОРОЙ ПРОХОД: ДОБАВЛЯЕМ НЕСОВПАВШИЕ СТРОКИ ИЗ СТОЛБЦА 1
    For i = 1 To UBound(dataArray1, 1)
        If Not matchedRows1.Exists(i) Then
            If Not IsEmpty(dataArray1(i, 1)) Then
                ' ЕСЛИ НУЖНО УДАЛЯТЬ НЕСОВПАДАЮЩИЕ - ПРОПУСКАЕМ
                If deleteNonMatching <> "ДА" Then
                    newData1(newIndex, 1) = dataArray1(i, 1)
                    newIndex = newIndex + 1
                End If
            End If
        End If
    Next i
    
    ' ТРЕТИЙ ПРОХОД: ДОБАВЛЯЕМ НЕСОВПАВШИЕ СТРОКИ ИЗ СТОЛБЦА 2
    For i = 1 To UBound(dataArray2, 1)
        If Not matchedRows2.Exists(i) Then
            If Not IsEmpty(dataArray2(i, 1)) Then
                ' ЕСЛИ НУЖНО УДАЛЯТЬ НЕСОВПАДАЮЩИЕ - ПРОПУСКАЕМ
                If deleteNonMatching <> "ДА" Then
                    ' Находим текущий максимальный индекс
                    Dim currentMax As Long
                    currentMax = newIndex
                    
                    ' Если нужно добавить в новую строку
                    If currentMax < newIndex Then
                        currentMax = newIndex
                    End If
                    
                    newData2(currentMax, 1) = dataArray2(i, 1)
                    If currentMax >= newIndex Then
                        newIndex = currentMax + 1
                    End If
                End If
            End If
        End If
    Next i
    
    ' ОПРЕДЕЛЯЕМ ФИНАЛЬНЫЙ РАЗМЕР ДАННЫХ
    Dim finalSize As Long
    finalSize = newIndex - 1
    
    ' ЗАПИСЫВАЕМ РЕЗУЛЬТАТЫ ОБРАТНО НА ЛИСТ
    ' Очищаем старые данные
    wsData.Range(wsData.Cells(2, col1), wsData.Cells(lastRow1 + lastRow2, col1)).ClearContents
    wsData.Range(wsData.Cells(2, col2), wsData.Cells(lastRow1 + lastRow2, col2)).ClearContents
    
    ' Записываем новые данные
    If finalSize > 0 Then
        wsData.Range(wsData.Cells(2, col1), wsData.Cells(finalSize + 1, col1)).value = newData1
        wsData.Range(wsData.Cells(2, col2), wsData.Cells(finalSize + 1, col2)).value = newData2
    End If
    
    ' ВЫДЕЛЯЕМ СОВПАДАЮЩИЕ СТРОКИ (если нужно)
    If highlightMatching = "ДА" Then
        wsData.UsedRange.Interior.ColorIndex = xlNone
        For i = 1 To finalSize
            If Not IsEmpty(newData1(i, 1)) And Not IsEmpty(newData2(i, 1)) Then
                Dim val1 As String, val2 As String
                val1 = Trim(CStr(newData1(i, 1)))
                val2 = Trim(CStr(newData2(i, 1)))
                
                Dim isMatch As Boolean
                isMatch = False
                
                If partialMatch = "ДА" Then
                    ' Проверяем частичное совпадение
                    If InStr(1, val1, val2, vbTextCompare) > 0 Or _
                       InStr(1, val2, val1, vbTextCompare) > 0 Then
                        isMatch = True
                    End If
                Else
                    ' Проверяем полное совпадение
                    If val1 = val2 Then
                        isMatch = True
                    End If
                End If
                
                If isMatch Then
                    wsData.Rows(i + 1).Interior.Color = RGB(198, 239, 206)
                End If
            End If
        Next i
    End If
    
    ' ВЫВОДИМ ОТЧЕТ
    Dim message As String
    Dim deletedCount As Long
    deletedCount = (UBound(dataArray1, 1) - matchedRows1.count) + (UBound(dataArray2, 1) - matchedRows2.count)
    
    message = "Операция сравнения завершена!" & vbNewLine & _
              "Найдено совпадений: " & matchCount & vbNewLine & _
              "Удалено строк: " & IIf(deleteNonMatching = "ДА", deletedCount, 0) & vbNewLine & _
              "Режим: " & IIf(partialMatch = "ДА", "частичное совпадение", "полное совпадение") & vbNewLine & _
              "Совпадающие строки выровнены друг напротив друга"
    
    MsgBox message, vbInformation

Cleanup:
    ' ВОССТАНАВЛИВАЕМ НАСТРОЙКИ EXCEL И ОЧИЩАЕМ ПАМЯТЬ
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.CutCopyMode = False
    
    ' ОЧИСТКА ОБЪЕКТОВ И ПАМЯТИ
    Set wsData = Nothing
    Set wsSettings = Nothing
    Set dict = Nothing
    Set matchedRows1 = Nothing
    Set matchedRows2 = Nothing
    Erase dataArray1
    Erase dataArray2
    Erase newData1
    Erase newData2
    Exit Sub

ErrorHandler:
    MsgBox "Произошла ошибка при сравнении данных: " & Err.Description & vbCrLf & _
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

' Функция для показа модального окна с настройками сравнения
Function ShowCompareSettingsConfirmation(compareCols As String, partialMatch As String, _
                                        deleteNonMatching As String, highlightMatching As String) As Boolean
    Dim message As String
    Dim response As VbMsgBoxResult
    
    ' Формируем сообщение с текущими настройками
    message = "Проверьте настройки сравнения данных:" & vbCrLf & vbCrLf
    
    ' Столбцы сравнения
    message = message & "- Столбцы сравнения: " & compareCols & vbCrLf
    
    ' Сравнение значений
    If partialMatch = "ДА" Then
        message = message & "- Сравнение значений: частичное" & vbCrLf
    Else
        message = message & "- Сравнение значений: полное" & vbCrLf
    End If
    
    ' Удаление строк если столбцы не совпадают
    If deleteNonMatching = "ДА" Then
        message = message & "- Удалить строки если столбцы не совпадают: да" & vbCrLf
    Else
        message = message & "- Удалить строки если столбцы не совпадают: нет" & vbCrLf
    End If
    
    ' Выделение строк зеленым если столбцы совпадают
    If highlightMatching = "ДА" Then
        message = message & "- Выделить строку зеленым если столбцы совпадают: да" & vbCrLf
    Else
        message = message & "- Выделить строку зеленым если столбцы совпадают: нет" & vbCrLf
    End If
    
    message = message & vbCrLf & "Начать сравнение данных с указанными настройками?"
    
    ' Показываем модальное окно с кнопками Да/Нет
    response = MsgBox(message, vbQuestion + vbYesNo + vbDefaultButton1, "Подтверждение настроек сравнения")
    
    ' Возвращаем True если пользователь нажал "Да"
    ShowCompareSettingsConfirmation = (response = vbYes)
End Function

