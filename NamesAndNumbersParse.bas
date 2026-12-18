' МАКРОС ПО ИЗВЛЕЧЕНИЮ НОМЕРА И НАИМЕНОВАНИЯ ИЗДЕЛИЯ ИЗ ТЕКСТА ПОДРОБНО
Sub NamesAndNumbersParse()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim destRow As Long
    Dim cellValue As String
    Dim parsedNumber As String
    Dim prefix As String
    Dim numberPart As String
    Dim suffix As String
    Dim ispolnenie As String
    Dim textBeforeNumber As String
    Dim regEx As Object
    Dim matches As Object
    Dim match As Object
    Dim dict As Object
    Dim key As Variant
    Dim sourceData As Variant
    Dim destData() As Variant
    Dim colorData() As Variant
    Dim totalRows As Long
    Dim maxRows As Long
    
    ' Отключаем ресурсоемкие функции Excel
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.CutCopyMode = False
    
    ' Устанавливаем обработку ошибок
    On Error GoTo ErrorHandler
    
    ' Устанавливаем текущий лист
    Set ws = ActiveSheet
    
    ' Проверяем, есть ли данные в столбце A (столбец 1)
    lastRow = ws.Cells(ws.Rows.count, 1).End(xlUp).Row
    If lastRow < 2 Then ' Начинаем со 2 строки
        MsgBox "Нет данных в столбце A начиная со 2 строки", vbExclamation
        GoTo CleanUp
    End If
    
    ' Загружаем данные в массив (начиная со 2 строки)
    sourceData = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 1)).value
    
    ' Определяем размеры
    totalRows = UBound(sourceData, 1)
    
    ' ИНИЦИАЛИЗИРУЕМ МАССИВЫ С ЗАПАСОМ
    maxRows = totalRows
    ReDim destData(1 To maxRows, 1 To 5)
    ReDim colorData(1 To maxRows, 1 To 1)
    
    destRow = 1
    
    ' СОЗДАЕМ ОБЪЕКТ РЕГУЛЯРНОГО ВЫРАЖЕНИЯ
    Set regEx = CreateObject("VBScript.RegExp")
    With regEx
        .pattern = "([A-ZА-Я]{4})\.(\d+)\.([^-\s]+)(?:-(\d+))?"
        .ignoreCase = False
        .Global = False
        .MultiLine = False
    End With
    
    ' ВЫВОД ПРОГРЕССА В СТАТУС БАР
    Application.StatusBar = "Начинаем обработку " & totalRows & " строк..."
    
    ' Проходим по данным в массиве
    For i = 1 To totalRows
        cellValue = Trim(sourceData(i, 1))
        
        If cellValue <> "" Then
            ' Сбрасываем переменные
            parsedNumber = ""
            prefix = ""
            numberPart = ""
            suffix = ""
            ispolnenie = ""
            textBeforeNumber = ""
            
            ' Ищем номер по шаблону
            If regEx.Test(cellValue) Then
                Set matches = regEx.Execute(cellValue)
                If matches.count > 0 Then
                    Set match = matches(0)
                    parsedNumber = match.value
                    
                    prefix = match.SubMatches(0)
                    numberPart = match.SubMatches(1)
                    suffix = match.SubMatches(2)
                    
                    If match.SubMatches.count > 3 Then
                        ispolnenie = match.SubMatches(3)
                    End If
                    
                    ' Находим текст ДО номера
                    Dim numberPos As Long
                    numberPos = InStr(cellValue, parsedNumber)
                    If numberPos > 0 Then
                        textBeforeNumber = Trim(Left(cellValue, numberPos - 1))
                    End If
                    
                    ' Заполняем массив
                    destData(destRow, 1) = textBeforeNumber      ' B: Наименование
                    destData(destRow, 2) = "'" & prefix           ' C: Префикс
                    destData(destRow, 3) = "'" & numberPart       ' D: Номер
                    destData(destRow, 4) = "'" & suffix           ' E: Суффикс
                    destData(destRow, 5) = IIf(ispolnenie <> "", "'" & ispolnenie, "") ' F: Исполнение
                    
                    colorData(destRow, 1) = 0 ' Без подсветки
                End If
            Else
                ' Номер не найден - только наименование
                destData(destRow, 1) = cellValue                  ' B: Наименование
                destData(destRow, 2) = ""                          ' C: пусто
                destData(destRow, 3) = ""                          ' D: пусто
                destData(destRow, 4) = ""                          ' E: пусто
                destData(destRow, 5) = ""                          ' F: пусто
                
                colorData(destRow, 1) = 2 ' Красная подсветка
            End If
            
            destRow = destRow + 1
        End If
        
        ' ВЫВОД ПРОГРЕССА БЕЗ ЗАДЕРЖЕК
        If i Mod 5000 = 0 Then
            Application.StatusBar = "Обработано: " & i & " из " & totalRows & " строк..."
            DoEvents
        End If
    Next i
    
    ' Если нет данных для обработки
    If destRow = 1 Then
        MsgBox "Нет данных для обработки в столбце A", vbExclamation
        GoTo CleanUp
    End If
    
    ' ПРИМЕНЯЕМ ФОРМАТИРОВАНИЕ КО ВСЕМУ ЛИСТУ (кроме заливки)
    ApplyStandardFormatting ws, lastRow
    
    ' Очищаем область вывода (столбцы B-F начиная со 2 строки) - только содержимое
    ws.Range("B2:F" & ws.Rows.count).ClearContents
    
    ' Выгружаем массив на лист (только заполненные строки)
    If destRow - 1 > 0 Then
        ws.Range("B2").Resize(destRow - 1, 5).value = destData
    End If
    
    ' Проверка дубликатов в исходных данных
    Set dict = CreateObject("Scripting.Dictionary")
    
    Application.StatusBar = "Проверка дубликатов..."
    
    For i = 1 To destRow - 1
        key = sourceData(i, 1)
        If key <> "" Then
            If dict.Exists(key) Then
                dict(key) = dict(key) + 1
            Else
                dict.Add key, 1
            End If
        End If
    Next i
    
    ' Применяем цветовое форматирование (ПОСЛЕ основного форматирования)
    Application.StatusBar = "Применение цветового форматирования..."
    
    For i = 1 To destRow - 1
        key = sourceData(i, 1)
        If key <> "" And dict(key) > 1 Then
            ' Желтый фон для дубликатов
            ws.Range("B" & (i + 1) & ":F" & (i + 1)).Interior.Color = RGB(255, 255, 0)
        ElseIf colorData(i, 1) = 2 Then
            ' Красный фон для строк без номера
            ws.Range("B" & (i + 1) & ":F" & (i + 1)).Interior.Color = RGB(255, 0, 0)
        End If
    Next i
    
    ' Сообщение о результатах
    Dim message As String
    Dim foundCount As Long
    Dim duplicateCount As Long
    Dim noNumberCount As Long
    
    ' Подсчет статистики
    foundCount = 0
    duplicateCount = 0
    noNumberCount = 0
    
    For i = 1 To destRow - 1
        If destData(i, 2) <> "" Then foundCount = foundCount + 1
        If colorData(i, 1) = 2 Then noNumberCount = noNumberCount + 1
    Next i
    
    For Each key In dict.Keys
        If dict(key) > 1 Then duplicateCount = duplicateCount + dict(key)
    Next key
    
    message = "Обработка завершена!" & vbCrLf & _
              "Всего строк: " & (destRow - 1) & vbCrLf & _
              "Найдено номеров: " & foundCount & vbCrLf & _
              "Строк без номера: " & noNumberCount & vbCrLf & _
              "Дубликатов: " & duplicateCount
    
    MsgBox message, vbInformation

CleanUp:
    ' ВОССТАНАВЛИВАЕМ НАСТРОЙКИ EXCEL И ОЧИЩАЕМ ПАМЯТЬ
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.StatusBar = False
    Application.CutCopyMode = False
    
    ' ПОЛНАЯ ОЧИСТКА ОБЪЕКТОВ И ПАМЯТИ
    Set regEx = Nothing
    Set dict = Nothing
    Set matches = Nothing
    Set match = Nothing
    Erase sourceData
    Erase destData
    Erase colorData
    
    Exit Sub

ErrorHandler:
    MsgBox "Произошла ошибка: " & Err.Description & vbCrLf & _
           "Номер ошибки: " & Err.Number & vbCrLf & _
           "Строка: " & i, vbCritical
    Resume CleanUp
End Sub

' Функция для применения стандартного форматирования к строкам данных (со 2-й и ниже)
Sub ApplyStandardFormatting(ws As Worksheet, lastRow As Long)
    Dim dataRange As Range
    
    ' Проверяем, есть ли данные для форматирования
    If lastRow < 2 Then Exit Sub
    
    ' Определяем диапазон: все столбцы, строки со 2-й до lastRow
    Set dataRange = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, ws.Columns.count))
    
    ' Сбрасываем всё форматирование (шрифты, заливки, границы и т.п.)
    dataRange.ClearFormats
    
    ' Применяем стандартное форматирование ТОЛЬКО К ДАННЫМ (строки 2 и ниже)
    With dataRange
        .Font.Name = "Arial"           ' Шрифт
        .Font.Size = 10                ' Размер шрифта
        .Font.Bold = False             ' Не жирный
        .Font.Color = RGB(0, 0, 0)     ' Черный цвет
        .HorizontalAlignment = xlLeft  ' Выравнивание по левому краю
        .VerticalAlignment = xlCenter  ' Выравнивание по центру по вертикали
        .WrapText = False              ' Перенос текста отключён
        .Borders.LineStyle = xlNone    ' Нет границ
        .Interior.Color = xlNone       ' Нет заливки
        .RowHeight = 15                 ' Высота строк
    End With
    
    ' Устанавливаем ширину ВСЕХ столбцов = 30
    ws.Cells.ColumnWidth = 30
    
    ' ПЕРВУЮ СТРОКУ НЕ ТРОГАЕМ - ОСТАВЛЯЕМ БЕЛОЙ
    ' (убрал форматирование шапки)
    
End Sub

' Вспомогательная функция IIf
Function IIf(condition As Boolean, truePart As Variant, falsePart As Variant) As Variant
    If condition Then
        IIf = truePart
    Else
        IIf = falsePart
    End If
End Function

