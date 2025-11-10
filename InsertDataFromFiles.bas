Attribute VB_Name = "InsertDataFromFiles"
' МАКРОС ВСТАВКА ДАННЫХ ИЗ НЕСКОЛЬКИХ ФАЙЛОВ (ОПТИМИЗИРОВАННАЯ ВЕРСИЯ)
Sub InsertDataFromMultipleFiles()
    Dim wbTarget As Workbook, wbSource As Workbook
    Dim wsTarget As Worksheet, wsSource As Worksheet, wsSettings As Worksheet
    Dim sourceFolderPath As String
    Dim fileCollection As Collection
    Dim filePath As Variant
    Dim processedFiles As Long, totalFiles As Long
    Dim currentFile As Long
    Dim targetStartRowsDynamic() As Long ' ДИНАМИЧЕСКИЕ СТРОКИ ДЛЯ ВСТАВКИ
    
    ' Настройки из листа "Настройки"
    Set wsSettings = ThisWorkbook.Sheets("Настройки")
    
    ' Получаем настройки из указанных строк
    sourceFolderPath = Trim(wsSettings.Range("B43").value)
    Dim sourceSheet As String: sourceSheet = Trim(wsSettings.Range("B44").value)
    Dim sourceCopyCols As String: sourceCopyCols = Trim(wsSettings.Range("B45").value)
    Dim sourceCopyRows As String: sourceCopyRows = Trim(wsSettings.Range("B46").value)
    Dim sourceStartRows As String: sourceStartRows = Trim(wsSettings.Range("B47").value)
    
    Dim targetSheet As String: targetSheet = Trim(wsSettings.Range("B48").value)
    Dim targetPasteCols As String: targetPasteCols = Trim(wsSettings.Range("B49").value)
    Dim targetStartRows As String: targetStartRows = Trim(wsSettings.Range("B50").value)
    
    ' ПРОВЕРЯЕМ ОБЯЗАТЕЛЬНЫЕ ПАРАМЕТРЫ
    If sourceFolderPath = "" Then
        MsgBox "Ошибка: Не указан путь к папке с файлами!", vbExclamation
        Exit Sub
    End If
    
    ' ПРОВЕРЯЕМ СУЩЕСТВОВАНИЕ ПАПКИ
    If Dir(sourceFolderPath, vbDirectory) = "" Then
        MsgBox "Ошибка: Папка не найдена по пути: " & sourceFolderPath, vbExclamation
        Exit Sub
    End If
    
    ' ПОЛУЧАЕМ СПИСОК ФАЙЛОВ ИЗ ПАПКИ
    Set fileCollection = GetExcelFilesFromFolder(sourceFolderPath)
    totalFiles = fileCollection.count
    
    If totalFiles = 0 Then
        MsgBox "В указанной папке не найдено Excel файлов!", vbExclamation
        Exit Sub
    End If
    
    ' ПОКАЗЫВАЕМ МОДАЛЬНОЕ ОКНО ПОДТВЕРЖДЕНИЯ С НАСТРОЙКАМИ
    If Not ShowMultipleFilesSettingsConfirmation(sourceFolderPath, totalFiles, sourceSheet, _
                                                sourceCopyCols, sourceCopyRows, sourceStartRows, _
                                                targetSheet, targetPasteCols, targetStartRows) Then
        Exit Sub
    End If
    
    ' МАКСИМАЛЬНАЯ ОПТИМИЗАЦИЯ ДЛЯ БОЛЬШОГО КОЛИЧЕСТВА ФАЙЛОВ
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.StatusBar = "Подготовка к обработке " & totalFiles & " файлов..."
    
    ' Устанавливаем обработку ошибок
    On Error GoTo ErrorHandler
    
    ' Целевой файл
    Set wbTarget = ThisWorkbook
    On Error Resume Next
    Set wsTarget = wbTarget.Sheets(targetSheet)
    If Err.Number <> 0 Then
        MsgBox "Не удалось найти лист '" & targetSheet & "' в целевом файле", vbExclamation
        GoTo Cleanup
    End If
    On Error GoTo 0
    
    ' ИНИЦИАЛИЗИРУЕМ ДИНАМИЧЕСКИЕ СТРОКИ ДЛЯ ВСТАВКИ
    Dim targetRowsArray() As String
    targetRowsArray = Split(targetStartRows, ",")
    ReDim targetStartRowsDynamic(UBound(targetRowsArray))
    
    ' Определяем стартовые строки для вставки
    For k = 0 To UBound(targetRowsArray)
        ' Если указана строка 0 или отрицательная - начинаем с первой свободной строки
        If CLng(Trim(targetRowsArray(k))) <= 0 Then
            targetStartRowsDynamic(k) = FindNextEmptyRow(wsTarget, ColumnLetterToNumber(Trim(Split(targetPasteCols, ",")(k))))
        Else
            targetStartRowsDynamic(k) = CLng(Trim(targetRowsArray(k)))
        End If
    Next k
    
    ' ОБРАБАТЫВАЕМ КАЖДЫЙ ФАЙЛ
    processedFiles = 0
    currentFile = 0
    
    For Each filePath In fileCollection
        currentFile = currentFile + 1
        
        ' Обновляем статус в строке состояния
        Application.StatusBar = "Обработка файла " & currentFile & " из " & totalFiles & " - " & Dir(filePath)
        
        ' Обрабатываем каждый файл с улучшенной безопасностью
        If ProcessSingleFileOptimized(CStr(filePath), sourceSheet, sourceCopyCols, sourceCopyRows, _
                                    sourceStartRows, wsTarget, targetPasteCols, targetStartRowsDynamic) Then
            processedFiles = processedFiles + 1
            
            ' ОБНОВЛЯЕМ ДИНАМИЧЕСКИЕ СТРОКИ ДЛЯ СЛЕДУЮЩЕГО ФАЙЛА
            UpdateTargetStartRows wsTarget, targetPasteCols, targetStartRowsDynamic
        End If
        
        ' Периодически очищаем память (каждые 100 файлов)
        If currentFile Mod 100 = 0 Then
            DoEvents
            ClearMemory
        End If
    Next filePath
    
    ' Финальное сообщение
    Application.StatusBar = False
    MsgBox "Обработка завершена!" & vbNewLine & _
           "Всего файлов: " & totalFiles & vbNewLine & _
           "Успешно обработано: " & processedFiles & vbNewLine & _
           "Не удалось обработать: " & (totalFiles - processedFiles), vbInformation

Cleanup:
    ' ВОССТАНАВЛИВАЕМ НАСТРОЙКИ EXCEL
    Application.StatusBar = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.CutCopyMode = False
    
    ' ОЧИСТКА ПАМЯТИ
    ClearMemory
    Set fileCollection = Nothing
    Set wsTarget = Nothing
    Set wsSettings = Nothing
    Set wbTarget = Nothing
    Exit Sub

ErrorHandler:
    Application.StatusBar = False
    MsgBox "Произошла ошибка при обработке файлов: " & Err.Description & vbNewLine & _
           "Номер ошибки: " & Err.Number & vbNewLine & _
           "Обработано файлов: " & processedFiles & " из " & totalFiles, vbCritical
    Resume Cleanup
End Sub



' ФУНКЦИЯ ДЛЯ ПОКАЗА МОДАЛЬНОГО ОКНА С НАСТРОЙКАМИ ДЛЯ НЕСКОЛЬКИХ ФАЙЛОВ
Function ShowMultipleFilesSettingsConfirmation(folderPath As String, fileCount As Long, _
                                              sourceSheet As String, sourceCopyCols As String, _
                                              sourceCopyRows As String, sourceStartRows As String, _
                                              targetSheet As String, targetPasteCols As String, _
                                              targetStartRows As String) As Boolean
    Dim message As String
    Dim response As VbMsgBoxResult
    
    ' Формируем сообщение с текущими настройками
    message = "Проверьте настройки вставки данных из нескольких файлов:" & vbCrLf & vbCrLf
    
    ' Путь к папке (обрезаем если слишком длинный)
    If Len(folderPath) > 200 Then
        message = message & "- ПУТЬ К ПАПКЕ: " & vbCrLf & Left(folderPath, 100) & "..." & vbCrLf
    Else
        message = message & "- ПУТЬ К ПАПКЕ: " & vbCrLf & folderPath & vbCrLf
    End If
    
    message = message & "- НАЙДЕНО ФАЙЛОВ: " & fileCount & vbCrLf
    
    message = message & vbCrLf & "ИСХОДНЫЕ ФАЙЛЫ:" & vbCrLf
    message = message & "- Название листа: " & sourceSheet & vbCrLf
    message = message & "- Столбцы для копирования: " & sourceCopyCols & vbCrLf
    message = message & "- Строки для копирования: " & sourceCopyRows & vbCrLf
    message = message & "- Начинать со строки: " & sourceStartRows & vbCrLf
    
    message = message & vbCrLf & "ЦЕЛЕВОЙ ФАЙЛ:" & vbCrLf
    message = message & "- Название листа: " & targetSheet & vbCrLf
    message = message & "- Столбцы для вставки: " & targetPasteCols & vbCrLf
    message = message & "- Начинать со строки: " & targetStartRows & vbCrLf
    
    message = message & vbCrLf & "Начать обработку всех файлов с указанными настройками?"
    
    ' Показываем модальное окно с кнопками Да/Нет
    response = MsgBox(message, vbQuestion + vbYesNo + vbDefaultButton1, "Подтверждение настроек для нескольких файлов")
    
    ' Возвращаем True если пользователь нажал "Да"
    ShowMultipleFilesSettingsConfirmation = (response = vbYes)
End Function
' ФУНКЦИЯ ДЛЯ ОБНОВЛЕНИЯ СТАРТОВЫХ СТРОК ДЛЯ СЛЕДУЮЩЕГО ФАЙЛА
Sub UpdateTargetStartRows(wsTarget As Worksheet, targetPasteCols As String, ByRef targetStartRows() As Long)
    Dim targetColsArray() As String
    Dim k As Integer
    
    targetColsArray = Split(targetPasteCols, ",")
    
    For k = 0 To UBound(targetColsArray)
        ' Находим следующую свободную строку в каждом столбце
        targetStartRows(k) = FindNextEmptyRow(wsTarget, ColumnLetterToNumber(Trim(targetColsArray(k))))
    Next k
End Sub
' ФУНКЦИЯ ДЛЯ ПОИСКА СЛЕДУЮЩЕЙ СВОБОДНОЙ СТРОКИ
Function FindNextEmptyRow(ws As Worksheet, columnNumber As Integer) As Long
    If columnNumber = 0 Then
        FindNextEmptyRow = 1
        Exit Function
    End If
    
    ' Находим последнюю заполненную ячейку в столбце
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.count, columnNumber).End(xlUp).Row
    
    ' Если последняя ячейка пустая - начинаем с первой строки
    If ws.Cells(lastRow, columnNumber).value = "" Then
        FindNextEmptyRow = lastRow
    Else
        FindNextEmptyRow = lastRow + 1
    End If
End Function
' ОПТИМИЗИРОВАННАЯ ФУНКЦИЯ ДЛЯ ОБРАБОТКИ ОДНОГО ФАЙЛА
Function ProcessSingleFileOptimized(filePath As String, sourceSheet As String, sourceCopyCols As String, _
                                  sourceCopyRows As String, sourceStartRows As String, _
                                  wsTarget As Worksheet, targetPasteCols As String, _
                                  targetStartRows() As Long) As Boolean
    
    Dim wbSource As Workbook
    Dim wsSource As Worksheet
    Dim k As Integer
    
    On Error GoTo ErrorHandler
    
    ProcessSingleFileOptimized = False
    
    ' БЫСТРАЯ ПРОВЕРКА ДОСТУПНОСТИ ФАЙЛА
    If Not IsFileAvailableQuick(filePath) Then
        ' Не показываем сообщение для каждого файла - только логируем
        Debug.Print "Файл недоступен: " & filePath
        Exit Function
    End If
    
    ' БЕЗОПАСНОЕ ОТКРЫТИЕ ФАЙЛА С ЯВНЫМИ НАСТРОЙКАМИ
    Set wbSource = OpenWorkbookSafely(filePath)
    If wbSource Is Nothing Then
        Exit Function
    End If
    
    ' Пытаемся установить лист источника
    On Error Resume Next
    Set wsSource = wbSource.Sheets(sourceSheet)
    If Err.Number <> 0 Then
        ' Пропускаем файл если лист не найден
        Debug.Print "Не удалось найти лист '" & sourceSheet & "' в файле '" & Dir(filePath) & "'"
        CloseWorkbookSafely wbSource
        Exit Function
    End If
    On Error GoTo 0
    
    ' Разделяем настройки на массивы (один раз)
    Dim sourceColsArray() As String, sourceRowsArray() As String, sourceStartRowsArray() As String
    Dim targetColsArray() As String
    
    sourceColsArray = Split(sourceCopyCols, ",")
    
    ' Обрабатываем строки для копирования
    If LCase(Trim(sourceCopyRows)) = "все" Then
        sourceStartRowsArray = Split(sourceStartRows, ",")
    Else
        sourceRowsArray = Split(sourceCopyRows, ",")
        sourceStartRowsArray = Split(sourceStartRows, ",")
    End If
    
    targetColsArray = Split(targetPasteCols, ",")
    
    ' Быстрая проверка соответствия массивов
    If UBound(sourceColsArray) <> UBound(targetColsArray) Then
        Debug.Print "Ошибка в настройках для файла " & Dir(filePath) & ": количество элементов не совпадает!"
        GoTo FileCleanup
    End If
    
    ' Копируем данные для каждой пары столбцов
    For k = 0 To UBound(sourceColsArray)
        If Not ProcessSingleColumn(wsSource, wsTarget, sourceColsArray(k), targetColsArray(k), _
                                 sourceCopyRows, sourceStartRowsArray, sourceRowsArray, _
                                 targetStartRows(k), k) Then
            ' Продолжаем обработку даже если один столбец не удался
            Debug.Print "Ошибка при обработке столбца " & sourceColsArray(k) & " в файле " & Dir(filePath)
        End If
    Next k
    
    ProcessSingleFileOptimized = True

FileCleanup:
    ' ГАРАНТИРОВАННОЕ ЗАКРЫТИЕ ФАЙЛА
    CloseWorkbookSafely wbSource
    
    Set wsSource = Nothing
    Set wbSource = Nothing
    Exit Function

ErrorHandler:
    Debug.Print "Ошибка при обработке файла " & filePath & ": " & Err.Description
    ProcessSingleFileOptimized = False
    Resume FileCleanup
End Function

' ФУНКЦИЯ ДЛЯ ОБРАБОТКИ ОДНОГО СТОЛБЦА (ОБНОВЛЕННАЯ)
Function ProcessSingleColumn(wsSource As Worksheet, wsTarget As Worksheet, _
                           sourceCol As String, targetCol As String, _
                           sourceCopyRows As String, sourceStartRowsArray() As String, _
                           sourceRowsArray() As String, targetRow As Long, _
                           columnIndex As Integer) As Boolean
    
    Dim sourceColNum As Integer, targetColNum As Integer
    Dim sourceRowNum As Long, targetRowNum As Long
    Dim lastSourceRow As Long
    
    On Error GoTo ErrorHandler
    
    ProcessSingleColumn = False
    
    ' Быстрое преобразование столбцов
    sourceColNum = ColumnLetterToNumber(Trim(sourceCol))
    targetColNum = ColumnLetterToNumber(Trim(targetCol))
    targetRowNum = targetRow ' Уже передается как Long
    
    If sourceColNum = 0 Or targetColNum = 0 Then
        Exit Function
    End If
    
    ' Определяем строку источника
    If LCase(Trim(sourceCopyRows)) = "все" Then
        sourceRowNum = CLng(Trim(sourceStartRowsArray(columnIndex)))
    Else
        sourceRowNum = CLng(Trim(sourceRowsArray(columnIndex)))
    End If
    
    ' Обрабатываем данные в зависимости от режима
    If LCase(Trim(sourceCopyRows)) = "все" Then
        ' РЕЖИМ "ВСЕ" - копируем все данные
        lastSourceRow = wsSource.Cells(wsSource.Rows.count, sourceColNum).End(xlUp).Row
        
        If lastSourceRow >= sourceRowNum Then
            Dim dataRange As Range
            Dim dataValues() As Variant
            Dim rowCount As Long
            
            ' Используем более быстрый метод определения диапазона
            With wsSource
                Set dataRange = .Range(.Cells(sourceRowNum, sourceColNum), .Cells(lastSourceRow, sourceColNum))
            End With
            
            dataValues = dataRange.value
            rowCount = UBound(dataValues, 1)
            
            ' Вставляем данные в целевой файл
            wsTarget.Cells(targetRowNum, targetColNum).Resize(rowCount, 1).value = dataValues
            
            ' Debug.Print "Скопировано " & rowCount & " строк из столбца " & sourceCol & " в строку " & targetRowNum
        End If
    Else
        ' РЕЖИМ КОНКРЕТНЫХ СТРОК
        If sourceRowNum <= wsSource.Rows.count Then
            Dim singleValue As Variant
            singleValue = wsSource.Cells(sourceRowNum, sourceColNum).value
            wsTarget.Cells(targetRowNum, targetColNum).value = singleValue
            
            ' Debug.Print "Скопирована строка " & sourceRowNum & " из столбца " & sourceCol & " в строку " & targetRowNum
        End If
    End If
    
    ProcessSingleColumn = True
    Exit Function

ErrorHandler:
    ProcessSingleColumn = False
End Function

' БЕЗОПАСНОЕ ОТКРЫТИЕ ФАЙЛА
Function OpenWorkbookSafely(filePath As String) As Workbook
    On Error GoTo ErrorHandler
    
    ' Открываем файл с минимальными настройками для скорости и безопасности
    Set OpenWorkbookSafely = Workbooks.Open( _
        fileName:=filePath, _
        UpdateLinks:=0, _
        ReadOnly:=True, _
        IgnoreReadOnlyRecommended:=True, _
        Notify:=False, _
        CorruptLoad:=xlNormalLoad, _
        Local:=True, _
        AddToMru:=False)
    
    Exit Function

ErrorHandler:
    Debug.Print "Ошибка при открытии файла " & filePath & ": " & Err.Description
    Set OpenWorkbookSafely = Nothing
End Function

' БЕЗОПАСНОЕ ЗАКРЫТИЕ ФАЙЛА
Sub CloseWorkbookSafely(wb As Workbook)
    On Error Resume Next ' Игнорируем ошибки при закрытии
    
    If Not wb Is Nothing Then
        wb.Saved = True ' Помечаем как сохраненный чтобы избежать диалоговых окон
        wb.Close SaveChanges:=False
    End If
    
    On Error GoTo 0
End Sub

' БЫСТРАЯ ПРОВЕРКА ДОСТУПНОСТИ ФАЙЛА
Function IsFileAvailableQuick(filePath As String) As Boolean
    On Error Resume Next
    ' Быстрая проверка через Dir
    If Len(Dir(filePath)) > 0 Then
        IsFileAvailableQuick = True
    Else
        IsFileAvailableQuick = False
    End If
    On Error GoTo 0
End Function

' ФУНКЦИЯ ДЛЯ ПОЛУЧЕНИЯ СПИСКА EXCEL ФАЙЛОВ ИЗ ПАПКИ (ОПТИМИЗИРОВАННАЯ)
Function GetExcelFilesFromFolder(folderPath As String) As Collection
    Dim fileCollection As New Collection
    Dim fileName As String
    Dim fileExtensions() As String
    Dim i As Integer, j As Integer
    
    ' Добавляем обратный слеш если его нет
    If Right(folderPath, 1) <> "\" Then
        folderPath = folderPath & "\"
    End If
    
    ' Все возможные расширения Excel
    fileExtensions = Split("*.xls,*.xlsx,*.xlsm,*.xlsb", ",")
    
    For i = 0 To UBound(fileExtensions)
        fileName = Dir(folderPath & fileExtensions(i))
        
        Do While fileName <> ""
            ' Пропускаем временные файлы Excel и скрытые файлы
            If Left(fileName, 2) <> "~$" And (GetAttr(folderPath & fileName) And vbHidden) = 0 Then
                ' Проверяем дубликаты (на случай пересечения расширений)
                Dim isDuplicate As Boolean
                isDuplicate = False
                
                For j = 1 To fileCollection.count
                    If fileCollection(j) = folderPath & fileName Then
                        isDuplicate = True
                        Exit For
                    End If
                Next j
                
                If Not isDuplicate Then
                    fileCollection.Add folderPath & fileName
                End If
            End If
            fileName = Dir()
        Loop
    Next i
    
    Set GetExcelFilesFromFolder = fileCollection
End Function

' ФУНКЦИЯ ДЛЯ ОЧИСТКИ ПАМЯТИ
Sub ClearMemory()
    On Error Resume Next
    Application.CutCopyMode = False
    
    ' Сборка мусора для VBA
    Dim i As Long
    For i = 1 To 5
        DoEvents
    Next i
    
    ' Очистка clipboard
    Dim objData As Object
    Set objData = New DataObject
    objData.Clear
    
    Set objData = Nothing
    On Error GoTo 0
End Sub

' ФУНКЦИЯ ПРЕОБРАЗОВАНИЯ БУКВЕННОГО ОБОЗНАЧЕНИЯ СТОЛБЦА В ЧИСЛОВОЙ НОМЕР
Function ColumnLetterToNumber(columnRef As String) As Integer
    Dim columnNum As Integer
    Dim i As Integer
    Dim char As String
    
    On Error GoTo ErrorHandler
    
    columnRef = UCase(Trim(columnRef))
    
    If IsNumeric(columnRef) Then
        columnNum = CInt(columnRef)
        If columnNum >= 1 And columnNum <= 16384 Then
            ColumnLetterToNumber = columnNum
        Else
            ColumnLetterToNumber = 0
        End If
        Exit Function
    End If
    
    columnNum = 0
    For i = 1 To Len(columnRef)
        char = Mid(columnRef, i, 1)
        ' Проверяем что символ является буквой A-Z
        If char < "A" Or char > "Z" Then
            ColumnLetterToNumber = 0
            Exit Function
        End If
        columnNum = columnNum * 26 + (Asc(char) - Asc("A") + 1)
    Next i
    
    If columnNum >= 1 And columnNum <= 16384 Then
        ColumnLetterToNumber = columnNum
    Else
        ColumnLetterToNumber = 0
    End If
    
    Exit Function
    
ErrorHandler:
    ' В СЛУЧАЕ ОШИБКИ ВОЗВРАЩАЕМ 0
    ColumnLetterToNumber = 0
End Function

' ФУНКЦИЯ НОРМАЛИЗАЦИИ ИМЕНИ СТОЛБЦА
Function GetColumnName(columnRef As String) As String
    Dim columnNum As Integer
    
    If Not IsNumeric(columnRef) Then
        GetColumnName = UCase(Trim(columnRef))
    Else
        columnNum = CInt(columnRef)
        GetColumnName = GetColumnLetter(columnNum)
    End If
End Function

' ФУНКЦИЯ ПРЕОБРАЗОВАНИЯ ЧИСЛОВОГО НОМЕРА СТОЛБЦА В БУКВЕННОЕ ОБОЗНАЧЕНИЕ
Function GetColumnLetter(columnNumber As Integer) As String
    Dim columnLetter As String
    Dim remainder As Integer
    
    If columnNumber < 1 Or columnNumber > 16384 Then
        GetColumnLetter = CStr(columnNumber)
        Exit Function
    End If
    
    ' АЛГОРИТМ ПРЕОБРАЗОВАНИЯ ЧИСЛА В БУКВЕННОЕ ПРЕДСТАВЛЕНИЕ
    columnLetter = ""
    While columnNumber > 0
        remainder = (columnNumber - 1) Mod 26
        
        columnLetter = Chr(65 + remainder) & columnLetter
        
        columnNumber = (columnNumber - remainder - 1) \ 26
    Wend
    
    GetColumnLetter = columnLetter
End Function

' ФУНКЦИЯ ПРОВЕРКИ ДОСТУПНОСТИ ФАЙЛА
Function IsFileAvailable(filePath As String) As Boolean
    Dim fileNumber As Integer
    Dim errorDescription As String
    
    On Error Resume Next
    fileNumber = FreeFile()  
    
    Open filePath For Input Lock Read As #fileNumber
    
    If Err.Number = 0 Then
        Close fileNumber
        IsFileAvailable = True
    Else
        ' ФАЙЛ НЕ ДОСТУПЕН - АНАЛИЗИРУЕМ ПРИЧИНУ
        Select Case Err.Number
            Case 70
                errorDescription = "Файл открыт другим пользователем или программой"
            Case 75
                errorDescription = "Ошибка доступа к файлу"
            Case 76
                errorDescription = "Путь не найден"
            Case Else
                errorDescription = "Ошибка " & Err.Number & ": " & Err.Description
        End Select
        
        Debug.Print "Файл недоступен: " & errorDescription
        IsFileAvailable = False
    End If
    
    ' ВОССТАНАВЛИВАЕМ СТАНДАРТНУЮ ОБРАБОТКУ ОШИБОК
    On Error GoTo 0
End Function
