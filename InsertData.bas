Attribute VB_Name = "InsertData"
' МАКРОС ВСТАВКА ДАННЫХ ИЗ ДРУГОГО ФАЙЛА
Sub InsertDataFromFileWithoutComparison()
    Dim wbTarget As Workbook, wbSource As Workbook
    Dim wsTarget As Worksheet, wsSource As Worksheet, wsSettings As Worksheet
    Dim sourceFilePath As String
    Dim fileAlreadyOpen As Boolean
    Dim i As Long, k As Integer
    
    ' Настройки из листа "Настройки"
    Set wsSettings = ThisWorkbook.Worksheets(Settings.SHEET_NAME)
    
    ' Получаем настройки из указанных строк
    sourceFilePath = Trim(wsSettings.Range(Settings.INSERT_SOURCE_FILE).Value)
    Dim sourceSheet As String: sourceSheet = Trim(wsSettings.Range(Settings.INSERT_SOURCE_SHEET).Value)
    Dim sourceCopyCols As String: sourceCopyCols = Trim(wsSettings.Range(Settings.INSERT_SOURCE_COLUMNS).Value)
    Dim sourceStartRows As String: sourceStartRows = Trim(wsSettings.Range(Settings.INSERT_SOURCE_ROWS).Value)
    
    Dim targetSheet As String: targetSheet = Trim(wsSettings.Range(Settings.INSERT_TARGET_SHEET).Value)
    Dim targetPasteCols As String: targetPasteCols = Trim(wsSettings.Range(Settings.INSERT_TARGET_COLUMNS).Value)
    Dim targetStartRows As String: targetStartRows = Trim(wsSettings.Range(Settings.INSERT_TARGET_ROWS).Value)
    
    ' ПРОВЕРЯЕМ ОБЯЗАТЕЛЬНЫЕ ПАРАМЕТРЫ
    If sourceFilePath = "" Then
        MsgBox "Ошибка: Не указан путь к исходному файлу!", vbExclamation
        Exit Sub
    End If
    
    ' ПРОВЕРЯЕМ СУЩЕСТВОВАНИЕ ФАЙЛА
    If Dir(sourceFilePath) = "" Then
        MsgBox "Ошибка: Файл не найден по пути: " & sourceFilePath, vbExclamation
        Exit Sub
    End If
    
    ' ПРОВЕРКА ДОСТУПНОСТИ ФАЙЛА
    If Not IsFileAvailable(sourceFilePath) Then
        MsgBox "Файл недоступен для чтения!" & vbNewLine & _
               "Возможные причины:" & vbNewLine & _
               "• Файл открыт другим пользователем" & vbNewLine & _
               "• Файл открыт в другом окне Excel" & vbNewLine & _
               "• Нет прав доступа к файлу" & vbNewLine & vbNewLine & _
               "Путь: " & sourceFilePath, vbExclamation
        Exit Sub
    End If
    
    ' Разделяем настройки на массивы
    Dim sourceColsArray() As String, sourceRowsArray() As String
    Dim targetColsArray() As String, targetRowsArray() As String
    
    sourceColsArray = Split(sourceCopyCols, ",")
    sourceRowsArray = Split(sourceStartRows, ",")
    targetColsArray = Split(targetPasteCols, ",")
    targetRowsArray = Split(targetStartRows, ",")
    
    ' Проверяем, что количество элементов совпадает
    If UBound(sourceColsArray) <> UBound(sourceRowsArray) Or _
       UBound(sourceColsArray) <> UBound(targetColsArray) Or _
       UBound(sourceColsArray) <> UBound(targetRowsArray) Then
        MsgBox "Ошибка: Количество элементов в настройках не совпадает! Проверьте, что во всех полях одинаковое количество значений, разделенных запятыми.", vbExclamation
        Exit Sub
    End If
    
    ' ПОКАЗЫВАЕМ МОДАЛЬНОЕ ОКНО ПОДТВЕРЖДЕНИЯ С НАСТРОЙКАМИ
    If Not ShowInsertSettingsConfirmation(sourceFilePath, sourceSheet, sourceCopyCols, sourceStartRows, _
                                        targetSheet, targetPasteCols, targetStartRows) Then
        Exit Sub
    End If
    
    ' ОТКЛЮЧАЕМ РЕСУРСОЕМКИЕ ФУНКЦИИ EXCEL
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ' Устанавливаем обработку ошибок
    On Error GoTo ErrorHandler
    
    ' ПРОВЕРЯЕМ, ОТКРЫТ ЛИ УЖЕ ФАЙЛ (НАДЕЖНЫЙ СПОСОБ)
    fileAlreadyOpen = False
    Dim wb As Workbook
    For Each wb In Workbooks
        If wb.FullName = sourceFilePath Then
            Set wbSource = wb
            fileAlreadyOpen = True
            Exit For
        End If
    Next wb
    
    ' Если файл не открыт, открываем его
    If Not fileAlreadyOpen Then
        Set wbSource = Workbooks.Open(sourceFilePath, ReadOnly:=True)
    End If
    
    ' Пытаемся установить лист источника
    On Error Resume Next
    Set wsSource = wbSource.Sheets(sourceSheet)
    If Err.Number <> 0 Then
        MsgBox "Не удалось найти лист '" & sourceSheet & "' в файле '" & Dir(sourceFilePath) & "'", vbExclamation
        GoTo Cleanup
    End If
    On Error GoTo 0
    
    ' Целевой файл
    Set wbTarget = ThisWorkbook
    On Error Resume Next
    Set wsTarget = wbTarget.Sheets(targetSheet)
    If Err.Number <> 0 Then
        MsgBox "Не удалось найти лист '" & targetSheet & "' в целевом файле", vbExclamation
        GoTo Cleanup
    End If
    On Error GoTo 0
    
    ' Копируем данные для каждой пары столбцов
    For k = 0 To UBound(sourceColsArray)
        ' Преобразуем строки в номера столбцов (поддержка букв и цифр)
        Dim sourceColNum As Integer
        Dim targetColNum As Integer
        Dim sourceRowNum As Long
        Dim targetRowNum As Long
        
        sourceColNum = ColumnLetterToNumber(Trim(sourceColsArray(k)))
        targetColNum = ColumnLetterToNumber(Trim(targetColsArray(k)))
        sourceRowNum = CLng(Trim(sourceRowsArray(k)))
        targetRowNum = CLng(Trim(targetRowsArray(k)))
        
        ' Проверяем корректность преобразования столбцов
        If sourceColNum = 0 Then
            MsgBox "Ошибка: Неверно указан столбец источника '" & Trim(sourceColsArray(k)) & "'", vbExclamation
            GoTo Cleanup
        End If
        
        If targetColNum = 0 Then
            MsgBox "Ошибка: Неверно указан целевой столбец '" & Trim(targetColsArray(k)) & "'", vbExclamation
            GoTo Cleanup
        End If
        
        ' Находим последнюю строку с данными в исходном столбце
        Dim lastSourceRow As Long
        lastSourceRow = wsSource.Cells(wsSource.Rows.count, sourceColNum).End(xlUp).Row
        
        ' Копируем данные только если есть что копировать
        If lastSourceRow >= sourceRowNum Then
            Dim dataRange As Range
            Set dataRange = wsSource.Range(wsSource.Cells(sourceRowNum, sourceColNum), _
                                          wsSource.Cells(lastSourceRow, sourceColNum))
            
            ' ОПТИМИЗАЦИЯ: Используем прямое присвоение значений вместо Copy/Paste
            Dim dataValues() As Variant
            dataValues = dataRange.value
            
            ' Вставляем в целевой файл
            wsTarget.Cells(targetRowNum, targetColNum).Resize(UBound(dataValues, 1), 1).value = dataValues
            
        Else
            MsgBox "В исходном файле в столбце " & GetColumnName(Trim(sourceColsArray(k))) & " нет данных, начиная со строки " & sourceRowNum, vbInformation
        End If
    Next k
    
    ' Сообщение об успешном завершении
    MsgBox "Данные успешно вставлены из файла!" & vbNewLine & _
           "Обработано столбцов: " & (UBound(sourceColsArray) + 1), vbInformation

Cleanup:
    ' ВОССТАНАВЛИВАЕМ НАСТРОЙКИ EXCEL И ОЧИЩАЕМ ПАМЯТИ
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.CutCopyMode = False
    
    ' ЗАКРЫВАЕМ ИСХОДНЫЙ ФАЙЛ ТОЛЬКО ЕСЛИ МЫ ЕГО ОТКРЫВАЛИ
    If Not fileAlreadyOpen And Not wbSource Is Nothing Then
        wbSource.Close SaveChanges:=False
    End If
    
    ' ОЧИСТКА ОБЪЕКТОВ
    Set dataRange = Nothing
    Set wsSource = Nothing
    Set wsTarget = Nothing
    Set wsSettings = Nothing
    Set wbSource = Nothing
    Set wbTarget = Nothing
    Erase sourceColsArray
    Erase sourceRowsArray
    Erase targetColsArray
    Erase targetRowsArray
    Erase dataValues
    Exit Sub

ErrorHandler:
    MsgBox "Произошла ошибка при вставке данных: " & Err.Description & vbNewLine & _
           "Номер ошибки: " & Err.Number & vbNewLine & _
           "Источник: " & sourceFilePath, vbCritical
    Resume Cleanup
End Sub

' Функция для показа модального окна с настройками вставки данных
Function ShowInsertSettingsConfirmation(sourceFilePath As String, sourceSheet As String, _
                                       sourceCopyCols As String, sourceStartRows As String, _
                                       targetSheet As String, targetPasteCols As String, _
                                       targetStartRows As String) As Boolean
    Dim message As String
    Dim response As VbMsgBoxResult
    
    ' Формируем сообщение с текущими настройками
    message = "Проверьте настройки вставки данных из файла:" & vbCrLf & vbCrLf
    
    ' Путь к файлу (обрезаем если слишком длинный)
    If Len(sourceFilePath) > 200 Then
        message = message & "- ПУТЬ К ФАЙЛУ: " & vbCrLf & Left(sourceFilePath, 100) & "..." & vbCrLf
    Else
        message = message & "- ПУТЬ К ФАЙЛУ: " & vbCrLf & sourceFilePath & vbCrLf
    End If
    
    message = message & vbCrLf & "ИСХОДНЫЙ ФАЙЛ:" & vbCrLf
    
    ' Название листа (исходный файл)
    message = message & "- Название листа (исходный файл): " & sourceSheet & vbCrLf
    
    ' Столбцы для копирования (исходный файл) - обновляем текст
    message = message & "- Столбцы для копирования (исходный файл): " & sourceCopyCols & vbCrLf
    
    ' Копировать начиная со строки (исходный файл)
    message = message & "- Копировать начиная со строки (исходный файл): " & sourceStartRows & vbCrLf
    
    message = message & vbCrLf & "ЦЕЛЕВОЙ ФАЙЛ:" & vbCrLf
    
    ' Название листа (целевой файл)
    message = message & "- Название листа (целевой файл): " & targetSheet & vbCrLf
    
    ' Столбцы для вставки (целевой файл) - обновляем текст
    message = message & "- Столбцы для вставки (целевой файл): " & targetPasteCols & vbCrLf
    
    ' Копировать начиная со строки (целевой файл)
    message = message & "- Копировать начиная со строки (целевой файл): " & targetStartRows & vbCrLf
    
    message = message & vbCrLf & "Начать вставку данных с указанными настройками?"
    
    ' Показываем модальное окно с кнопками Да/Нет
    response = MsgBox(message, vbQuestion + vbYesNo + vbDefaultButton1, "Подтверждение настроек вставки данных")
    
    ' Возвращаем True если пользователь нажал "Да"
    ShowInsertSettingsConfirmation = (response = vbYes)
End Function
