Attribute VB_Name = "CountDuplicates"
' МАКРОС ДЛЯ ПОДСЧЕТА ПОВТОРЯЮЩИХСЯ ЗНАЧЕНИЙ В СТОЛБЦЕ A
Sub CountDuplicates()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim dict As Object
    Dim key As Variant
    Dim sourceData As Variant
    Dim resultData() As Variant
    Dim totalRows As Long
    Dim maxRows As Long
    Dim userResponse As VbMsgBoxResult
    
    ' Показываем инструкцию перед запуском
    userResponse = MsgBox("ДАННЫЙ МАКРОС ВЫПОЛНЯЕТ СЛЕДУЮЩИЕ ДЕЙСТВИЯ:" & vbCrLf & vbCrLf & _
                         "1. Анализирует значения в столбце A (начиная со 2 строки)" & vbCrLf & _
                         "2. Подсчитывает количество повторений каждого значения" & vbCrLf & _
                         "3. Записывает количество повторений в столбец B напротив каждого значения" & vbCrLf & _
                         "4. Применяет стандартное форматирование ко всем данным" & vbCrLf & _
                         "5. Выводит статистику по результатам обработки" & vbCrLf & vbCrLf & _
                         "ВНИМАНИЕ:" & vbCrLf & _
                         "- Данные в столбце B будут заменены!" & vbCrLf & _
                         "- Форматирование листа будет сброшено!" & vbCrLf & vbCrLf & _
                         "Продолжить выполнение макроса?", _
                         vbYesNo + vbQuestion, "Инструкция по работе макроса")
    
    ' Проверяем ответ пользователя
    If userResponse = vbNo Then
        MsgBox "Выполнение макроса отменено.", vbInformation, "Отмена"
        Exit Sub
    End If
    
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
    
    ' Проверяем, есть ли данные в столбце A начиная со 2 строки
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "Нет данных в столбце A начиная со 2 строки", vbExclamation
        GoTo CleanUp
    End If
    
    ' Загружаем данные в массив (начиная со 2 строки)
    sourceData = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 1)).value
    
    ' Определяем размеры
    totalRows = UBound(sourceData, 1)
    
    ' ИНИЦИАЛИЗИРУЕМ МАССИВЫ С ЗАПАСОМ
    maxRows = totalRows
    ReDim resultData(1 To maxRows, 1 To 1)  ' Результаты в столбец B
    
    ' СОЗДАЕМ СЛОВАРЬ ДЛЯ ПОДСЧЕТА ПОВТОРЕНИЙ
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' ВЫВОД ПРОГРЕССА В СТАТУС БАР
    Application.StatusBar = "Начинаем подсчет повторений для " & totalRows & " строк..."
    
    ' ПЕРВЫЙ ПРОХОД: ПОДСЧИТЫВАЕМ КОЛИЧЕСТВО КАЖДОГО ЗНАЧЕНИЯ
    For i = 1 To totalRows
        key = Trim(sourceData(i, 1))
        
        If key <> "" Then
            dict(key) = dict(key) + 1
        End If
        
        ' ВЫВОД ПРОГРЕССА БЕЗ ЗАДЕРЖЕК
        If i Mod 5000 = 0 Then
            Application.StatusBar = "Подсчет значений: " & i & " из " & totalRows & " строк..."
            DoEvents
        End If
    Next i
    
    ' ВТОРОЙ ПРОХОД: ЗАПОЛНЯЕМ МАССИВ РЕЗУЛЬТАТОВ
    Application.StatusBar = "Формирование результатов..."
    
    For i = 1 To totalRows
        key = Trim(sourceData(i, 1))
        
        If key <> "" Then
            ' Записываем количество повторений
            resultData(i, 1) = dict(key)
        Else
            resultData(i, 1) = ""
        End If
        
        ' ВЫВОД ПРОГРЕССА
        If i Mod 5000 = 0 Then
            Application.StatusBar = "Запись результатов: " & i & " из " & totalRows & " строк..."
            DoEvents
        End If
    Next i
    
    ' ПРИМЕНЯЕМ ФОРМАТИРОВАНИЕ КО ВСЕМУ ЛИСТУ
    ApplyStandardFormatting ws, lastRow
    
    ' Очищаем столбец B начиная со 2 строки (только содержимое)
    ws.Range("B2:B" & ws.Rows.Count).ClearContents
    
    ' Выгружаем массив результатов на лист
    If totalRows > 0 Then
        ws.Range("B2").Resize(totalRows, 1).value = resultData
    End If
    
    ' Сообщение о результатах
    Dim message As String
    Dim duplicateCount As Long
    Dim uniqueCount As Long
    Dim emptyCount As Long
    
    ' Подсчет статистики
    duplicateCount = 0
    uniqueCount = 0
    emptyCount = 0
    
    For i = 1 To totalRows
        key = Trim(sourceData(i, 1))
        If key = "" Then
            emptyCount = emptyCount + 1
        Else
            If dict(key) > 1 Then
                duplicateCount = duplicateCount + 1
            Else
                uniqueCount = uniqueCount + 1
            End If
        End If
    Next i
    
    message = "Подсчет повторений завершен!" & vbCrLf & _
              "Всего строк: " & totalRows & vbCrLf & _
              "Уникальных значений: " & uniqueCount & vbCrLf & _
              "Строк с дубликатами: " & duplicateCount & vbCrLf & _
              "Пустых строк: " & emptyCount & vbCrLf & _
              "Всего уникальных ключей: " & dict.Count
    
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
    Set dict = Nothing
    Erase sourceData
    Erase resultData
    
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
    Set dataRange = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, ws.Columns.Count))
    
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
        .RowHeight = 15                ' Высота строк
    End With
    
    ' Устанавливаем ширину ВСЕХ столбцов = 30
    ws.Cells.ColumnWidth = 30
End Sub

