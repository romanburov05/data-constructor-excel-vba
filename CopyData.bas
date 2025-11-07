Attribute VB_Name = "CopyData"
' МАКРОС СРАВНЕНИЯ И КОПИРОВАНИЯ ДАННЫХ ИЗ ДРУГОГО ФАЙЛА
Sub CopyDataBetweenDifferentWorkbooks()
    Dim wbTarget As Workbook, wbSource As Workbook
    Dim wsTarget As Worksheet, wsSource As Worksheet, wsSettings As Worksheet
    Dim targetCol As Integer, sourceCol As Integer
    Dim lastTargetRow As Long, lastSourceRow As Long
    Dim sourceFilePath As String
    Dim fileAlreadyOpen As Boolean
    Dim dict As Object
    
    ' Настройки из листа "Настройки"
    Set wsSettings = ThisWorkbook.Sheets("Настройки")
    
    ' Получаем настройки из листа "Настройки"
    sourceFilePath = Trim(wsSettings.Range("B2").value)
    Dim sourceSheet As String: sourceSheet = Trim(wsSettings.Range("B3").value)
    Dim sourceColRef As String: sourceColRef = Trim(wsSettings.Range("B4").value)
    Dim sourceStartRow As Long: sourceStartRow = wsSettings.Range("B5").value
    Dim sourceCopyCols As String: sourceCopyCols = Trim(wsSettings.Range("B6").value)
    
    Dim targetSheet As String: targetSheet = Trim(wsSettings.Range("B7").value)
    Dim targetColRef As String: targetColRef = Trim(wsSettings.Range("B8").value)
    Dim targetStartRow As Long: targetStartRow = wsSettings.Range("B9").value
    Dim targetCopyCols As String: targetCopyCols = Trim(wsSettings.Range("B10").value)
    
    ' Преобразуем столбцы сравнения из букв в числа
    sourceCol = ColumnLetterToNumber(sourceColRef)
    targetCol = ColumnLetterToNumber(targetColRef)
    
    ' ПРОВЕРЯЕМ ОБЯЗАТЕЛЬНЫЕ ПАРАМЕТРЫ
    If sourceFilePath = "" Then
        MsgBox "Ошибка: Не указан путь к исходному файлу!", vbExclamation
        Exit Sub
    End If
    
    ' Проверяем корректность столбцов сравнения
    If sourceCol = 0 Then
        MsgBox "Ошибка: Неверно указан столбец сравнения источника '" & sourceColRef & "'", vbExclamation
        Exit Sub
    End If
    
    If targetCol = 0 Then
        MsgBox "Ошибка: Неверно указан столбец сравнения цели '" & targetColRef & "'", vbExclamation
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
    
    ' Разделяем столбцы копирования на массив
    Dim sourceColsArray() As String, targetColsArray() As String
    sourceColsArray = Split(sourceCopyCols, ",")
    targetColsArray = Split(targetCopyCols, ",")
    
    ' Проверяем, что количество столбцов совпадает
    If UBound(sourceColsArray) <> UBound(targetColsArray) Then
        MsgBox "Ошибка: Количество столбцов для копирования не совпадает!", vbExclamation
        Exit Sub
    End If
    
    ' ПОКАЗЫВАЕМ МОДАЛЬНОЕ ОКНО ПОДТВЕРЖДЕНИЯ С НАСТРОЙКАМИ
    If Not ShowCopyCompareSettingsConfirmation(sourceFilePath, sourceSheet, sourceColRef, _
                                              sourceCopyCols, sourceStartRow, _
                                              targetSheet, targetColRef, _
                                              targetCopyCols, targetStartRow) Then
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
    
    ' Находим последние строки
    lastTargetRow = wsTarget.Cells(wsTarget.Rows.count, targetCol).End(xlUp).Row
    lastSourceRow = wsSource.Cells(wsSource.Rows.count, sourceCol).End(xlUp).Row
    
    ' ПРОВЕРЯЕМ НАЛИЧИЕ ДАННЫХ
    If lastTargetRow < targetStartRow Then
        MsgBox "В целевом файле нет данных для обработки!", vbInformation
        GoTo Cleanup
    End If
    
    If lastSourceRow < sourceStartRow Then
        MsgBox "В исходном файле нет данных для копирования!", vbInformation
        GoTo Cleanup
    End If
    
    ' ОПТИМИЗАЦИЯ: СОЗДАЕМ СЛОВАРЬ ДЛЯ БЫСТРОГО ПОИСКА
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' ЗАГРУЖАЕМ ДАННЫЕ ИСТОЧНИКА В МАССИВ И СЛОВАРЬ
    Dim sourceData() As Variant
    Dim sourceKeyValues() As Variant
    Dim sourceColValues() As Variant
    Dim numCols As Integer
    
    numCols = UBound(sourceColsArray) + 1
    sourceKeyValues = wsSource.Range(wsSource.Cells(sourceStartRow, sourceCol), _
                                    wsSource.Cells(lastSourceRow, sourceCol)).value
    
    ' СОЗДАЕМ МАССИВ ДЛЯ ВСЕХ СТОЛБЦОВ ИСТОЧНИКА
    ReDim sourceColValues(1 To lastSourceRow - sourceStartRow + 1, 1 To numCols)
    
    Dim colIndex As Integer
    For colIndex = 0 To numCols - 1
        Dim sourceColNum As Integer
        sourceColNum = ColumnLetterToNumber(Trim(sourceColsArray(colIndex)))
        
        ' Проверяем корректность столбца источника
        If sourceColNum = 0 Then
            MsgBox "Ошибка: Неверно указан столбец источника '" & Trim(sourceColsArray(colIndex)) & "'", vbExclamation
            GoTo Cleanup
        End If
        
        Dim colData() As Variant
        colData = wsSource.Range(wsSource.Cells(sourceStartRow, sourceColNum), _
                                wsSource.Cells(lastSourceRow, sourceColNum)).value
        
        Dim rowIndex As Long
        For rowIndex = 1 To UBound(colData, 1)
            sourceColValues(rowIndex, colIndex + 1) = colData(rowIndex, 1)
        Next rowIndex
    Next colIndex
    
    ' ЗАПОЛНЯЕМ СЛОВАРЬ (ключ - значение поиска, значение - индекс строки)
    For i = 1 To UBound(sourceKeyValues, 1)
        If Not IsEmpty(sourceKeyValues(i, 1)) And sourceKeyValues(i, 1) <> "" Then
            Dim key As String
            key = CStr(sourceKeyValues(i, 1))
            If Not dict.Exists(key) Then
                dict.Add key, i ' Сохраняем индекс строки
            End If
        End If
    Next i
    
    ' ОСНОВНОЙ ЦИКЛ: ПЕРЕБИРАЕМ ЦЕЛЕВЫЕ СТРОКИ
    Dim targetData() As Variant
    targetData = wsTarget.Range(wsTarget.Cells(targetStartRow, targetCol), _
                               wsTarget.Cells(lastTargetRow, targetCol)).value
    
    Dim matchesFound As Long
    matchesFound = 0
    
    For i = 1 To UBound(targetData, 1)
        If Not IsEmpty(targetData(i, 1)) And targetData(i, 1) <> "" Then
            Dim searchValue As String
            searchValue = CStr(targetData(i, 1))
            
            ' БЫСТРЫЙ ПОИСК ЧЕРЕЗ СЛОВАРЬ
            If dict.Exists(searchValue) Then
                Dim sourceRowIndex As Long
                sourceRowIndex = dict(searchValue)
                
                ' КОПИРУЕМ ДАННЫЕ ИЗ ВСЕХ УКАЗАННЫХ СТОЛБЦОВ
                For colIndex = 0 To numCols - 1
                    Dim targetColNum As Integer
                    targetColNum = ColumnLetterToNumber(Trim(targetColsArray(colIndex)))
                    
                    ' Проверяем корректность целевого столбца
                    If targetColNum = 0 Then
                        MsgBox "Ошибка: Неверно указан целевой столбец '" & Trim(targetColsArray(colIndex)) & "'", vbExclamation
                        GoTo Cleanup
                    End If
                    
                    ' ЗАПИСЫВАЕМ ДАННЫЕ НАПРЯМУЮ
                    wsTarget.Cells(targetStartRow + i - 1, targetColNum).value = _
                        sourceColValues(sourceRowIndex, colIndex + 1)
                Next colIndex
                
                matchesFound = matchesFound + 1
            End If
        End If
    Next i
    
    ' Сообщение об успешном завершении
    Dim message As String
    message = "Операция завершена успешно!" & vbNewLine & _
              "Обработано строк: " & (lastTargetRow - targetStartRow + 1) & vbNewLine & _
              "Найдено совпадений: " & matchesFound & vbNewLine & _
              "Скопировано столбцов: " & numCols
    
    MsgBox message, vbInformation

Cleanup:
    ' ВОССТАНАВЛИВАЕМ НАСТРОЙКИ EXCEL И ОЧИЩАЕМ ПАМЯТЬ
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.CutCopyMode = False
    
    ' ЗАКРЫВАЕМ ИСХОДНЫЙ ФАЙЛ ТОЛЬКО ЕСЛИ МЫ ЕГО ОТКРЫВАЛИ
    If Not fileAlreadyOpen And Not wbSource Is Nothing Then
        wbSource.Close SaveChanges:=False
    End If
    
    ' ПОЛНАЯ ОЧИСТКА ОБЪЕКТОВ И ПАМЯТИ
    Set dict = Nothing
    Set wsSource = Nothing
    Set wsTarget = Nothing
    Set wsSettings = Nothing
    Set wbSource = Nothing
    Set wbTarget = Nothing
    Erase sourceColsArray
    Erase targetColsArray
    Erase sourceData
    Erase sourceKeyValues
    Erase sourceColValues
    Erase targetData
    Exit Sub

ErrorHandler:
    MsgBox "Произошла ошибка при копировании данных: " & Err.Description & vbNewLine & _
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

' Функция для показа модального окна с настройками сравнения и копирования
Function ShowCopyCompareSettingsConfirmation(sourceFilePath As String, sourceSheet As String, _
                                            sourceColRef As String, sourceCopyCols As String, _
                                            sourceStartRow As Long, targetSheet As String, _
                                            targetColRef As String, targetCopyCols As String, _
                                            targetStartRow As Long) As Boolean
    Dim message As String
    Dim response As VbMsgBoxResult
    
    ' Формируем сообщение с текущими настройками
    message = "Проверьте настройки сравнения и копирования данных:" & vbCrLf & vbCrLf
    
    ' Путь к файлу (обрезаем если слишком длинный)
    If Len(sourceFilePath) > 200 Then
        message = message & "- ПУТЬ К ФАЙЛУ: " & vbCrLf & Left(sourceFilePath, 80) & "..." & vbCrLf
    Else
        message = message & "- ПУТЬ К ФАЙЛУ: " & vbCrLf & sourceFilePath & vbCrLf
    End If
    
    message = message & vbCrLf & "ИСХОДНЫЙ ФАЙЛ:" & vbCrLf
    
    ' Название листа (исходный файл)
    message = message & "- Название листа (исходный файл): " & sourceSheet & vbCrLf
    
    ' Столбец сравнения (исходный файл)
    message = message & "- Столбец сравнения (исходный файл): " & sourceColRef & vbCrLf
    
    ' Столбцы для копирования (исходный файл)
    message = message & "- Столбцы для копирования (исходный файл): " & sourceCopyCols & vbCrLf
    
    ' Копировать начиная со строки (исходный файл)
    message = message & "- Копировать начиная со строки (исходный файл): " & sourceStartRow & vbCrLf
    
    message = message & vbCrLf & "ЦЕЛЕВОЙ ФАЙЛ:" & vbCrLf
    
    ' Название листа (целевой файл)
    message = message & "- Название листа (целевой файл): " & targetSheet & vbCrLf
    
    ' Столбец сравнения (целевой файл)
    message = message & "- Столбец сравнения (целевой файл): " & targetColRef & vbCrLf
    
    ' Столбцы для копирования (целевой файл)
    message = message & "- Столбцы для копирования (целевой файл): " & targetCopyCols & vbCrLf
    
    ' Копировать начиная со строки (целевой файл)
    message = message & "- Копировать начиная со строки (целевой файл): " & targetStartRow & vbCrLf
    
    message = message & vbCrLf & "Начать сравнение и копирование данных с указанными настройками?"
    
    ' Показываем модальное окно с кнопками Да/Нет
    response = MsgBox(message, vbQuestion + vbYesNo + vbDefaultButton1, "Подтверждение настроек сравнения и копирования")
    
    ' Возвращаем True если пользователь нажал "Да"
    ShowCopyCompareSettingsConfirmation = (response = vbYes)
End Function

' ===============================================================
' КОММЕНТАРИЙ К РАБОТЕ МАКРОСА:
'
' МАКРОС ДЛЯ СРАВНЕНИЯ И КОПИРОВАНИЯ ДАННЫХ МЕЖДУ ФАЙЛАМИ
'
' ПРИНЦИП РАБОТЫ:
' 1. Берет данные из ИСХОДНОГО файла и ищет совпадения в ЦЕЛЕВОМ файле
' 2. При нахождении совпадения копирует указанные столбцы из исходного в целевой
' 3. Использует быстрый поиск через словарь для оптимизации
'
' ВАЖНО: При дубликатах в исходном файле используется ПЕРВОЕ вхождение
'
' ПРИМЕР РАБОТЫ:
'
' ИСХОДНЫЙ ФАЙЛ (источник данных):
' | A    | B       | C       |
' |------|---------|---------|
' | Код  | ФИО     | Зарплата|
' | А001 | Иванов  | 1000    |
' | А002 | Петров  | 2000    |
' | А001 | Сидоров | 3000    | < ДУБЛИКАТ! Будет использована строка 1
' | А003 | Козлов  | 4000    |
'
' ЦЕЛЕВОЙ ФАЙЛ (до обработки):
' | A    | B     | C       |
' |------|-------|---------|
' | Код  | ФИО   | Зарплата|
' | А001 |       |         | < Ищет "А001" в исходном
' | А002 |       |         | < Ищет "А002" в исходном
' | А003 |       |         | < Ищет "А003" в исходном
'
' ЦЕЛЕВОЙ ФАЙЛ (после обработки):
' | A    | B      | C      |
' |------|--------|--------|
' | А001 | Иванов | 1000   | < Данные из строки 1 исходного
' | А002 | Петров | 2000   | < Данные из строки 2 исходного
' | А003 | Козлов | 4000   | < Данные из строки 4 исходного
'
' НАСТРОЙКИ В ЛИСТЕ "Настройки":
' B2  - Путь к исходному файлу
' B3  - Лист в исходном файле
' B4  - Столбец сравнения в исходном (например: "A")
' B5  - Начальная строка данных в исходном
' B6  - Столбцы для копирования из исходного (например: "B,C")
' B7  - Лист в целевом файле
' B8  - Столбец сравнения в целевом (например: "A")
' B9  - Начальная строка данных в целевом
' B10 - Столбцы для вставки в целевой (например: "B,C")
'
' ОСОБЕННОСТИ:
' - Исходный файл открывается в режиме ТОЛЬКО ДЛЯ ЧТЕНИЯ
' - При дубликатах в исходном файле используется ПЕРВАЯ найденная строка
' - Работает только с видимыми данными (не учитывает фильтры)
' - Автоматически определяет последние строки с данными
' ===============================================================
