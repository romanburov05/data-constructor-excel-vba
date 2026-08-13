Attribute VB_Name = "TotalSumMK"
Sub CheckTotalSumMK()
    Dim wbSource As Workbook
    Dim ws As Worksheet
    Dim filePath As Variant
    Dim totalSum As Double
    Dim controlSum As Double
    Dim lastRow As Long
    Dim i As Long
    Dim cellValue As Variant
    Dim controlRow As Long
    Dim foundB As Boolean
    Dim msg As String
    Dim numValue As Double
    Dim fileName As String
    Dim bRow As Long
    Dim bValue As Double
    Dim foundControlRow As Long
    Dim foundBRow As Long
    Dim foundControlValue As Double
    
    ' Отключаем обновление экрана и события для скорости
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    ' 1. Открываем диалог выбора файла
    filePath = Application.GetOpenFilename( _
        FileFilter:="Excel Files (*.xls*),*.xls*", _
        title:="Выберите файл для проверки", _
        MultiSelect:=False)
    
    ' Если пользователь отменил выбор
    If filePath = False Then
        MsgBox "Файл не выбран. Операция отменена.", vbExclamation, "Отмена"
        GoTo CleanUp
    End If
    
    ' Получаем имя файла из полного пути
    fileName = Dir(filePath)
    
    ' Открываем выбранный файл (только для чтения)
    Set wbSource = Workbooks.Open(filePath, ReadOnly:=True)
    
    ' Инициализация
    totalSum = 0
    controlSum = 0
    foundB = False
    bRow = 0
    bValue = 0
    foundControlRow = 0
    foundBRow = 0
    foundControlValue = 0
    
    ' 2. Проходим по всем листам выбранного файла для расчета суммы
    For Each ws In wbSource.Worksheets
        ' Определяем последнюю использованную строку в столбце A (1)
        lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        
        ' Перебираем строки со 2-й (предполагаем заголовки) до последней
        For i = 2 To lastRow
            cellValue = ws.Cells(i, 1).value
            
            ' Проверяем, содержит ли ячейка в столбце A значение "Б"
            If Not IsError(cellValue) Then
                If cellValue = "Б" Then
                    ' Проверяем, что в столбце 44 не "Т шт."
                    If Not IsError(ws.Cells(i, 44).value) Then
                        If ws.Cells(i, 44).value <> "Т шт." Then
                            ' Пытаемся получить число из ячейки (даже если текст)
                            If TryGetNumericValue(ws.Cells(i, 44).value, numValue) Then
                                totalSum = totalSum + numValue
                            End If
                        End If
                    End If
                End If
            End If
        Next i
        
        ' 3. Ищем контрольную сумму на листе "2"
        If ws.Name = "2" Then
            ' Перебираем ВСЕ строки с "Б" в столбце A на листе "2" (сверху вниз)
            For i = 2 To lastRow
                If Not IsError(ws.Cells(i, 1).value) Then
                    If ws.Cells(i, 1).value = "Б" Then
                        ' Проверяем, есть ли число в столбце 44 в этой строке
                        If Not IsError(ws.Cells(i, 44).value) Then
                            ' ПРОВЕРЯЕМ: если значение НЕ пустое И НЕ "Т шт."
                            If ws.Cells(i, 44).value <> "" And ws.Cells(i, 44).value <> "Т шт." Then
                                If TryGetNumericValue(ws.Cells(i, 44).value, bValue) Then
                                    ' Нашли число в строке с "Б"
                                    bRow = i
                                    
                                    ' Теперь поднимаемся на 4 строки ВВЕРХ
                                    controlRow = i - 4
                                    
                                    If controlRow >= 1 Then
                                        If Not IsError(ws.Cells(controlRow, 44).value) Then
                                            If TryGetNumericValue(ws.Cells(controlRow, 44).value, numValue) Then
                                                ' Нашли контрольную сумму!
                                                foundControlValue = numValue
                                                foundB = True
                                                foundControlRow = controlRow
                                                foundBRow = bRow
                                                controlSum = foundControlValue
                                                Exit For ' Выходим из цикла, так как нашли
                                            End If
                                        End If
                                    End If
                                    ' Если дошли сюда - значит на 4 строки выше нет числа
                                    ' Продолжаем поиск следующей "Б"
                                End If
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    Next ws
    
    ' Закрываем выбранный файл без сохранения
    wbSource.Close SaveChanges:=False
    
    ' 4. Формируем сообщение
    msg = "Файл: " & fileName & vbCrLf & vbCrLf
    
    If foundB Then
        msg = msg & "Общая сумма в МК: " & Format(controlSum, "0.00") & " (строка " & foundControlRow & ")" & vbCrLf
    Else
        msg = msg & "Общая сумма в МК: " & Format(controlSum, "0.00") & " (не найдена)" & vbCrLf
    End If
    
    msg = msg & "Рассчитанная общая сумма: " & Format(totalSum, "0.00") & vbCrLf & vbCrLf
    
    ' Проверяем совпадение сумм
    If Abs(totalSum - controlSum) < 0.0001 Then
        msg = msg & "Данные верны"
        MsgBox msg, vbInformation, "Результат проверки"
    Else
        msg = msg & "Данные НЕ ВЕРНЫ!" & vbCrLf & _
                    "Расхождение: " & Format(Abs(totalSum - controlSum), "0.00")
        MsgBox msg, vbCritical, "Результат проверки"
    End If

CleanUp:
    ' Включаем обратно обновление экрана и события
    Application.ScreenUpdating = True
    Application.EnableEvents = True
End Sub

' ------------------------------------------------------------
' ВСПОМОГАТЕЛЬНАЯ ФУНКЦИЯ для преобразования текста в число
' ------------------------------------------------------------
Function TryGetNumericValue(ByVal value As Variant, ByRef result As Double) As Boolean
    Dim strValue As String
    Dim cleanedValue As String
    
    ' Если это уже число - возвращаем его
    If IsNumeric(value) Then
        result = CDbl(value)
        TryGetNumericValue = True
        Exit Function
    End If
    
    ' Если это не текст - выходим
    If Not VarType(value) = vbString Then
        TryGetNumericValue = False
        Exit Function
    End If
    
    ' Преобразуем в строку
    strValue = CStr(value)
    
    ' Удаляем пробелы
    strValue = Trim(strValue)
    
    ' Заменяем запятую на точку (для единообразия)
    cleanedValue = Replace(strValue, ",", ".")
    
    ' Пробуем преобразовать в число
    On Error Resume Next
    result = CDbl(cleanedValue)
    On Error GoTo 0
    
    ' Проверяем, получилось ли преобразование
    If IsNumeric(cleanedValue) Then
        TryGetNumericValue = True
    Else
        ' Если не получилось, пробуем ещё вариант: если была запятая как разделитель тысяч
        cleanedValue = Replace(strValue, ",", "")
        On Error Resume Next
        result = CDbl(cleanedValue)
        On Error GoTo 0
        If IsNumeric(cleanedValue) Then
            TryGetNumericValue = True
        Else
            TryGetNumericValue = False
        End If
    End If
End Function

