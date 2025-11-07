Attribute VB_Name = "ClearAllData"
' МАКРОС ОЧИСТКИ ДАННЫХ
Sub ClearAllDataAndFormattingSimple()
    Dim headerRow As Range
    Dim response As VbMsgBoxResult
    Dim ws As Worksheet
    Dim autoFilterMode As Boolean
    Dim filterRange As Range
    
    ' Устанавливаем обработку ошибок
    On Error GoTo ErrorHandler
    
    ' ОТКЛЮЧАЕМ РЕСУРСОЕМКИЕ ФУНКЦИИ EXCEL
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    Set ws = ActiveSheet
    
    ' СОХРАНЯЕМ СОСТОЯНИЕ АВТОФИЛЬТРА
    autoFilterMode = ws.autoFilterMode
    If autoFilterMode Then
        Set filterRange = ws.AutoFilter.Range
    End If
    
    ' ПОДТВЕРЖДЕНИЕ С ПРЕДУПРЕЖДЕНИЕМ
    response = MsgBox("ВНИМАНИЕ: Все данные кроме первой строки будут безвозвратно удалены!" & vbCrLf & vbCrLf & _
                     "Вы уверены, что хотите продолжить?", _
                     vbExclamation + vbYesNo + vbDefaultButton2, _
                     "ПОДТВЕРЖДЕНИЕ ПОЛНОЙ ОЧИСТКИ")
    
    If response <> vbYes Then
        GoTo Cleanup
    End If
    
    ' РАСКРЫВАЕМ ВСЕ ФИЛЬТРЫ ПЕРЕД ОЧИСТКОЙ
    If autoFilterMode Then
        ShowAllFilteredData ws
    End If
    
    ' БЕЗОПАСНОЕ СОХРАНЕНИЕ ЗАГОЛОВКОВ (ТОЛЬКО ЗНАЧЕНИЯ И ФИЛЬТРЫ)
    Set headerRow = ws.Rows(1)
    
    ' СОХРАНЯЕМ ТОЛЬКО ДАННЫЕ ЗАГОЛОВКОВ В МАССИВ
    Dim headerData() As Variant
    headerData = headerRow.value
    
    ' ОЧИСТКА ТОЛЬКО ИСПОЛЬЗУЕМОГО ДИАПАЗОНА
    If Not ws.UsedRange Is Nothing Then
        With ws.UsedRange
            If .Rows.count > 1 Then
                ' Очищаем все, кроме первой строки
                .Offset(1, 0).Resize(.Rows.count - 1, .Columns.count).Clear
            End If
        End With
    End If
    
    ' УДАЛЯЕМ "ПРИЗРАЧНЫЕ" ЯЧЕЙКИ И ФОРМАТЫ
    CleanGhostCells ws
    
    ' ВОССТАНАВЛИВАЕМ ЗАГОЛОВКИ (ТОЛЬКО ЗНАЧЕНИЯ)
    ws.Rows(1).value = headerData
    
    ' ВОССТАНАВЛИВАЕМ АВТОФИЛЬТР ЕСЛИ ОН БЫЛ
    If autoFilterMode And Not filterRange Is Nothing Then
        ' Применяем автофильтр к тому же диапазону
        filterRange.AutoFilter
    End If
    
    ' ПРИМЕНЯЕМ ЧИСТОЕ ФОРМАТИРОВАНИЕ
    ApplyCleanFormatting
    
    ' ПРАВИЛЬНЫЙ ПЕРЕСЧЕТ ИСПОЛЬЗУЕМОГО ДИАПАЗОНА
    ResetUsedRange ws
    
    MsgBox "Очистка завершена успешно!" & vbCrLf & _
           "Удалены все данные и форматирование." & vbCrLf & _
           "Фильтр в первой строке сохранен.", _
           vbInformation, "Готово"

Cleanup:
    ' ВОССТАНАВЛИВАЕМ НАСТРОЙКИ EXCEL И ОЧИЩАЕМ ПАМЯТЬ
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.CutCopyMode = False
    
    Set headerRow = Nothing
    Set ws = Nothing
    Set filterRange = Nothing
    Erase headerData
    Exit Sub

ErrorHandler:
    MsgBox "Произошла ошибка при очистке данных: " & Err.Description & vbCrLf & _
           "Номер ошибки: " & Err.Number, vbCritical
    Resume Cleanup
End Sub
' ФУНКЦИЯ ДЛЯ РАСКРЫТИЯ ВСЕХ ФИЛЬТРОВ
Sub ShowAllFilteredData(ws As Worksheet)
    On Error Resume Next
    If ws.autoFilterMode Then
        ' Простой способ показать все данные - снять и восстановить фильтр
        Dim filterRange As Range
        Set filterRange = ws.AutoFilter.Range
        ws.autoFilterMode = False
        filterRange.AutoFilter
    End If
End Sub

' ФОРМАТИРОВАНИЯ
Sub ApplyCleanFormatting()
    Dim ws As Worksheet
    Dim autoFilterMode As Boolean
    Dim filterRange As Range
    
    ' Устанавливаем обработку ошибок
    On Error GoTo ErrorHandler
    
    Set ws = ActiveSheet
    
    ' СОХРАНЯЕМ СОСТОЯНИЕ АВТОФИЛЬТРА
    autoFilterMode = ws.autoFilterMode
    If autoFilterMode Then
        Set filterRange = ws.AutoFilter.Range
    End If
    
    ' ОТКЛЮЧАЕМ ОБНОВЛЕНИЯ ДЛЯ ФОРМАТИРОВАНИЯ
    Application.ScreenUpdating = False
    
    ' ОЧИСТКА ВСЕГО УСЛОВНОГО ФОРМАТИРОВАНИЯ
    ws.Cells.FormatConditions.Delete
    
    ' БАЗОВОЕ ФОРМАТИРОВАНИЕ ДЛЯ ВСЕХ ЯЧЕЕК
    With ws.Cells
        .ClearFormats
        .Font.Name = "Calibri"
        .Font.Size = 10
        .Font.Bold = False
        .Interior.pattern = xlNone
        .Interior.TintAndShade = 0
        .Interior.PatternTintAndShade = 0
        .Borders.LineStyle = xlNone
        .HorizontalAlignment = xlGeneral
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .NumberFormat = "General"
    End With
    
    ' УСТАНАВЛИВАЕМ СТАНДАРТНУЮ ВЫСОТУ СТРОК 15
    ws.Rows.RowHeight = 15
    
    ' УСТАНАВЛИВАЕМ СТАНДАРТНУЮ ШИРИНУ СТОЛБЦОВ
    ws.Columns.ColumnWidth = 30
    
    ' ФОРМАТИРОВАНИЕ ТОЛЬКО ДЛЯ ПЕРВОЙ СТРОКИ
    With ws.Rows(1)
        .Font.Size = 11
        .Font.Bold = True
        .HorizontalAlignment = xlCenter  ' Горизонтальное выравнивание по центру
        .VerticalAlignment = xlBottom    ' Вертикальное выравнивание по нижнему краю
        .WrapText = True
        ' Первую строку можно оставить с автоматической высотой или тоже установить 60
        .RowHeight = 60
    End With
    
    ' ВОССТАНАВЛИВАЕМ АВТОФИЛЬТР ЕСЛИ ОН БЫЛ
    If autoFilterMode And Not filterRange Is Nothing Then
        ' Применяем автофильтр к тому же диапазону
        filterRange.AutoFilter
    End If
    
    ' ПРАВИЛЬНЫЙ ПЕРЕСЧЕТ ИСПОЛЬЗУЕМОГО ДИАПАЗОНА
    ResetUsedRange ws

Cleanup:
    Application.ScreenUpdating = True
    Set ws = Nothing
    Set filterRange = Nothing
    Exit Sub

ErrorHandler:
    MsgBox "Ошибка при применении форматирования: " & Err.Description, vbExclamation
    Resume Cleanup
End Sub
' ОЧИСТКА "ПРИЗРАЧНЫХ" ЯЧЕЕК ЗА ПРЕДЕЛАМИ ИСПОЛЬЗУЕМОГО ДИАПАЗОНА
Sub CleanGhostCells(ws As Worksheet)
    On Error Resume Next
    
    Dim lastRow As Long, lastCol As Long
    Dim usedRng As Range
    Dim autoFilterMode As Boolean
    Dim filterRange As Range
    
    ' СОХРАНЯЕМ СОСТОЯНИЕ АВТОФИЛЬТРА
    autoFilterMode = ws.autoFilterMode
    If autoFilterMode Then
        Set filterRange = ws.AutoFilter.Range
    End If
    
    ' ОПРЕДЕЛЯЕМ РЕАЛЬНЫЕ ГРАНИЦЫ ДАННЫХ
    lastRow = ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    lastCol = ws.Cells.Find("*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).column
    
    ' ЕСЛИ ЕСТЬ ДАННЫЕ - ОЧИЩАЕМ ВСЕ, ЧТО ЗА ПРЕДЕЛАМИ
    If lastRow > 0 And lastCol > 0 Then
        ' ОЧИЩАЕМ ФОРМАТЫ И ДАННЫЕ ЗА ПРЕДЕЛАМИ ИСПОЛЬЗУЕМОЙ ОБЛАСТИ
        If lastRow < ws.Rows.count Then
            ws.Range(ws.Cells(lastRow + 1, 1), ws.Cells(ws.Rows.count, ws.Columns.count)).Clear
        End If
        If lastCol < ws.Columns.count Then
            ws.Range(ws.Cells(1, lastCol + 1), ws.Cells(ws.Rows.count, ws.Columns.count)).Clear
        End If
    Else
        ' ЕСЛИ НЕТ ДАННЫХ - ОЧИЩАЕМ ВЕСЬ ЛИСТ
        ws.Cells.Clear
    End If
    
    ' ВОССТАНАВЛИВАЕМ АВТОФИЛЬТР ЕСЛИ ОН БЫЛ
    If autoFilterMode And Not filterRange Is Nothing Then
        ' Применяем автофильтр к тому же диапазону
        filterRange.AutoFilter
    End If
    
    ' ПРАВИЛЬНЫЙ ПЕРЕСЧЕТ ИСПОЛЬЗУЕМОГО ДИАПАЗОНА
    ResetUsedRange ws
    
    Set usedRng = Nothing
    Set filterRange = Nothing
End Sub

Sub ResetUsedRange(ws As Worksheet)
    ' ПРАВИЛЬНЫЙ СПОСОБ ПЕРЕСЧЕТА UsedRange
    On Error Resume Next
    Dim tempRange As Range
    Set tempRange = ws.UsedRange ' Это вызовет пересчет UsedRange
    Set tempRange = Nothing
End Sub

