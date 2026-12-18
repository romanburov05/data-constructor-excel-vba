Attribute VB_Name = "Numbers"
' МАКРОС ПО ИЗВЛЕЧЕНИЮ НОМЕРА ИЗ ТЕКСТА
Sub ExtractNumbersOptimized()
    Dim lastRow As Long
    Dim i As Long
    Dim regEx As Object
    Dim matches As Object
    Dim dataArray() As Variant
    Dim resultArray() As Variant
    Dim processedCount As Long
    Dim ws As Worksheet
    
    ' Устанавливаем активный лист
    Set ws = ActiveSheet
    
    ' ОТКЛЮЧАЕМ РЕСУРСОЕМКИЕ ФУНКЦИИ EXCEL
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ' Устанавливаем обработку ошибок
    On Error GoTo ErrorHandler
    
    ' Создаем regex объект ОДИН РАЗ
    Set regEx = CreateRegExp(Settings.PRODUCT_NUMBER_PATTERN)
    
    ' Определяем последнюю строку в столбце A
    lastRow = Cells(Rows.count, 1).End(xlUp).Row
    
    ' ПРОВЕРКА НАЛИЧИЯ ДАННЫХ
    If lastRow < 2 Then
        MsgBox "Нет данных для обработки!", vbInformation
        GoTo Cleanup
    End If
    
    ' ВЫЗОВ МАКРОСА ДЛЯ ФОРМАТИРОВАНИЯ ПЕРЕД ОБРАБОТКОЙ
    ApplyStandardFormatting ws, lastRow, setColumnWidth:=True
    
    ' ОПТИМИЗАЦИЯ: ЗАГРУЖАЕМ ВСЕ ДАННЫЕ В МАССИВ ЗА 1 ОПЕРАЦИЮ
    dataArray = Range("A2:A" & lastRow).value
    
    ' СОЗДАЕМ МАССИВ ДЛЯ РЕЗУЛЬТАТОВ
    ReDim resultArray(1 To UBound(dataArray, 1), 1 To 1)
    processedCount = 0
    
    ' ОСНОВНОЙ ЦИКЛ ОБРАБОТКИ ДАННЫХ В ПАМЯТИ
    For i = 1 To UBound(dataArray, 1)
        If Not IsEmpty(dataArray(i, 1)) Then
            Dim cellValue As String
            cellValue = CStr(dataArray(i, 1))
            
            If cellValue <> "" Then
                ' ИСПОЛЬЗУЕМ ОДИН ОБЪЕКТ matches ДЛЯ ВСЕХ ОПЕРАЦИЙ
                Set matches = regEx.Execute(cellValue)
                
                If matches.count > 0 Then
                    resultArray(i, 1) = matches(0).value
                    processedCount = processedCount + 1
                Else
                    resultArray(i, 1) = "Не найден"
                End If
            Else
                resultArray(i, 1) = ""
            End If
        Else
            resultArray(i, 1) = ""
        End If
        
        ' ВЫВОД ПРОГРЕССА БЕЗ ЗАДЕРЖЕК
        If i Mod 5000 = 0 Then
            Application.StatusBar = "Обработано: " & i & " из " & UBound(dataArray, 1) & " строк..."
            DoEvents ' Разрешаем обновление статуса
        End If
    Next i
    
    ' ОПТИМИЗАЦИЯ: ВСТАВЛЯЕМ ВСЕ РЕЗУЛЬТАТЫ ЗА 1 ОПЕРАЦИЮ
    Range("B2:B" & lastRow).ClearContents
    If UBound(resultArray, 1) > 0 Then
        Range("B2").Resize(UBound(resultArray, 1), 1).value = resultArray
    End If

    
    ' Сообщение о результатах
    Dim message As String
    message = "Обработка завершена!" & vbCrLf & _
              "Всего строк: " & (lastRow - 1) & vbCrLf & _
              "Найдено номеров: " & processedCount
    
    MsgBox message, vbInformation

Cleanup:
    ' ВОССТАНАВЛИВАЕМ НАСТРОЙКИ EXCEL И ОЧИЩАЕМ ПАМЯТЬ
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.StatusBar = False
    Application.CutCopyMode = False
    
    ' ПОЛНАЯ ОЧИСТКА ОБЪЕКТОВ И ПАМЯТИ
    Set regEx = Nothing
    Set matches = Nothing
    Erase dataArray
    Erase resultArray
    Exit Sub

ErrorHandler:
    MsgBox "Произошла ошибка при извлечении номеров: " & Err.Description & vbCrLf & _
           "Номер ошибки: " & Err.Number & vbCrLf & _
           "Строка: " & i, vbCritical
    Resume Cleanup
End Sub
