Attribute VB_Name = "InsertData"
' МАКРОС ВСТАВКА ДАННЫХ ИЗ ДРУГОГО ФАЙЛА
Sub InsertDataFromFileWithoutComparison()
    Dim wbTarget As Workbook, wbSource As Workbook
    Dim wsTarget As Worksheet, wsSource As Worksheet, wsSettings As Worksheet
    Dim sourceFilePath As String
    Dim fileAlreadyOpen As Boolean
    Dim i As Long, k As Integer
    
    ' Настройки из листа "Настройки"
    Set wsSettings = ThisWorkbook.Sheets("Настройки")
    
    ' Получаем настройки из указанных строк
    sourceFilePath = Trim(wsSettings.Range("B14").value)
    Dim sourceSheet As String: sourceSheet = Trim(wsSettings.Range("B15").value)
    Dim sourceCopyCols As String: sourceCopyCols = Trim(wsSettings.Range("B16").value)
    Dim sourceStartRows As String: sourceStartRows = Trim(wsSettings.Range("B17").value)
    
    Dim targetSheet As String: targetSheet = Trim(wsSettings.Range("B18").value)
    Dim targetPasteCols As String: targetPasteCols = Trim(wsSettings.Range("B19").value)
    Dim targetStartRows As String: targetStartRows = Trim(wsSettings.Range("B20").value)
    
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

' Функция проверки доступности файла
Function IsFileAvailable(filePath As String) As Boolean
    Dim fileNumber As Integer
    Dim errorDescription As String
    
    On Error Resume Next
    fileNumber = FreeFile()
    
    ' Пытаемся открыть файл с эксклюзивной блокировкой
    Open filePath For Input Lock Read As #fileNumber
    If Err.Number = 0 Then
        Close fileNumber
        IsFileAvailable = True
    Else
        ' Анализируем тип ошибки
        Select Case Err.Number
            Case 70 ' Permission denied
                errorDescription = "Файл открыт другим пользователем или программой"
            Case 75 ' Path/file access error
                errorDescription = "Ошибка доступа к файлу"
            Case 76 ' Path not found
                errorDescription = "Путь не найден"
            Case Else
                errorDescription = "Ошибка " & Err.Number & ": " & Err.Description
        End Select
        
        Debug.Print "Файл недоступен: " & errorDescription
        IsFileAvailable = False
    End If
    On Error GoTo 0
End Function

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

