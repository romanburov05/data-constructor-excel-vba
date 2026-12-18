Attribute VB_Name = "NamesAndNumbers"
' МАКРОС ПО ИЗВЛЕЧЕНИЮ НОМЕРА И НАИМЕНОВАНИЯ ИЗДЕЛИЯ ИЗ ТЕКСТА
Sub ExtractNamesAndNumbers()
    Dim lastRow As Long
    Dim i As Long
    Dim regEx As Object, digitRegex As Object
    Dim matches As Object
    Dim dataArray() As Variant
    Dim resultNames() As Variant
    Dim resultNumbers() As Variant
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
    
    ' СОЗДАЕМ REGEX ОБЪЕКТЫ ОДИН РАЗ
    Set regEx = CreateRegExp(Settings.PRODUCT_NUMBER_PATTERN)
    Set digitRegex = CreateRegExp(Settings.NAME_PREFIX_PATTERN)
    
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
    
    ' СОЗДАЕМ МАССИВЫ ДЛЯ РЕЗУЛЬТАТОВ
    ReDim resultNames(1 To UBound(dataArray, 1), 1 To 1)
    ReDim resultNumbers(1 To UBound(dataArray, 1), 1 To 1)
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
                    Dim numberPart As String
                    numberPart = matches(0).value
                    
                    ' Извлекаем название - все что до номера
                    Dim numberPosition As Long
                    numberPosition = InStr(cellValue, numberPart)
                    
                    If numberPosition > 0 Then
                        ' Берем текст от начала до позиции номера
                        Dim namePart As String
                        namePart = Trim(Left(cellValue, numberPosition - 1))
                        
                        ' Очищаем название от цифр с закрывающей скобкой
                        Dim cleanName As String
                        cleanName = digitRegex.Replace(namePart, "")
                        
                        ' Сохраняем результаты в массивы
                        resultNames(i, 1) = Trim(cleanName)
                        resultNumbers(i, 1) = numberPart
                        processedCount = processedCount + 1
                    Else
                        resultNames(i, 1) = "Ошибка извлечения"
                        resultNumbers(i, 1) = numberPart
                    End If
                Else
                    resultNames(i, 1) = "Не найден"
                    resultNumbers(i, 1) = "Не найден"
                End If
            Else
                resultNames(i, 1) = ""
                resultNumbers(i, 1) = ""
            End If
        Else
            resultNames(i, 1) = ""
            resultNumbers(i, 1) = ""
        End If
        
        ' ВЫВОД ПРОГРЕССА БЕЗ ЗАДЕРЖЕК
        If i Mod 5000 = 0 Then
            Application.StatusBar = "Обработано: " & i & " из " & UBound(dataArray, 1) & " строк..."
            DoEvents
        End If
    Next i
    
    ' ОПТИМИЗАЦИЯ: ВСТАВЛЯЕМ ВСЕ РЕЗУЛЬТАТЫ ЗА 2 ОПЕРАЦИИ
    Range("B2:C" & lastRow).ClearContents
    
    ' Вставляем данные массивов
    If UBound(resultNames, 1) > 0 Then
        Range("B2").Resize(UBound(resultNames, 1), 1).value = resultNames
        Range("C2").Resize(UBound(resultNumbers, 1), 1).value = resultNumbers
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
    Set digitRegex = Nothing
    Set matches = Nothing
    Erase dataArray
    Erase resultNames
    Erase resultNumbers
    Exit Sub

ErrorHandler:
    MsgBox "Произошла ошибка при извлечении названий и номеров: " & Err.Description & vbCrLf & _
           "Номер ошибки: " & Err.Number & vbCrLf & _
           "Строка: " & i, vbCritical
    Resume Cleanup
End Sub
