Attribute VB_Name = "CopyFileNames"
' МАКРОС КОПИРОВАНИЯ ИМЕН ФАЙЛОВ ИЗ ПАПОК
Sub CopyFileNamesFromFolders()
    Dim wsSettings As Worksheet, wsTarget As Worksheet
    Dim folderPaths As String, targetColRef As String, startRow As Integer
    Dim targetCol As Integer
    Dim folders() As String, fileSystem As Object
    Dim i As Long, fileCount As Long, totalFiles As Long
    Dim folderPath As String
    Dim fileNames() As String
    Dim maxFiles As Long
    
    ' Настройки из листа "Настройки"
    Set wsSettings = ThisWorkbook.Sheets("Настройки")
    
    ' Получаем настройки из листа "Настройки"
    folderPaths = Trim(wsSettings.Range("B37").value)
    targetColRef = Trim(wsSettings.Range("B38").value)
    startRow = wsSettings.Range("B39").value
    
    ' Преобразуем обозначение столбца в число с поддержкой букв
    targetCol = ColumnLetterToNumber(targetColRef)
    
    ' Проверяем обязательные параметры
    If Trim(folderPaths) = "" Then
        MsgBox "Ошибка: Не указаны пути к папкам!", vbExclamation
        Exit Sub
    End If
    
    If targetCol <= 0 Then
        MsgBox "Ошибка: Неверно указан столбец '" & targetColRef & "'!", vbExclamation
        Exit Sub
    End If
    
    If startRow <= 0 Then
        MsgBox "Ошибка: Неверно указан номер строки!", vbExclamation
        Exit Sub
    End If
    
    ' ПОКАЗЫВАЕМ МОДАЛЬНОЕ ОКНО ПОДТВЕРЖДЕНИЯ С НАСТРОЙКАМИ
    If Not ShowCopySettingsConfirmation(folderPaths, targetColRef, startRow) Then
        Exit Sub
    End If
    
    ' ОТКЛЮЧАЕМ РЕСУРСОЕМКИЕ ФУНКЦИИ EXCEL
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ' Устанавливаем обработку ошибок
    On Error GoTo ErrorHandler
    
    ' Проверяем, что не превысим лимит строк Excel
    If startRow >= 1048576 Then
        MsgBox "Ошибка: Начальная строка превышает максимально допустимую (1,048,576)!", vbExclamation
        GoTo Cleanup
    End If
    
    ' Разделяем пути к папкам по запятой
    folders = Split(folderPaths, ",")
    
    ' Создаем объект для работы с файловой системой
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    
    ' Целевой лист (активный лист)
    Set wsTarget = ActiveSheet
    
    ' ОПТИМИЗАЦИЯ: Очищаем только используемый диапазон, а не весь столбец
    Dim lastRow As Long
    lastRow = wsTarget.Cells(wsTarget.Rows.count, targetCol).End(xlUp).Row
    If lastRow >= startRow Then
        wsTarget.Range(wsTarget.Cells(startRow, targetCol), wsTarget.Cells(lastRow, targetCol)).ClearContents
    End If
    
    ' ПРЕДВАРИТЕЛЬНЫЙ ПОДСЧЕТ ФАЙЛОВ И СОБИРАЕМ ИМЕНА В МАССИВ
    totalFiles = 0
    maxFiles = 1048576 - startRow + 1 ' Максимум файлов, которые можно вставить
    
    ' Первый проход: подсчитываем общее количество файлов
    For i = 0 To UBound(folders)
        folderPath = Trim(folders(i))
        If fileSystem.FolderExists(folderPath) Then
            Dim folder As Object
            Set folder = fileSystem.GetFolder(folderPath)
            totalFiles = totalFiles + folder.Files.count
            
            ' Проверяем, не превысим ли лимит Excel
            If totalFiles > maxFiles Then
                totalFiles = maxFiles
                Exit For
            End If
        End If
    Next i
    
    If totalFiles = 0 Then
        MsgBox "Файлы не найдены в указанных папках!", vbExclamation
        GoTo Cleanup
    End If
    
    ' ОГРАНИЧИВАЕМ РАЗМЕР МАССИВА ДО ЛИМИТА EXCEL
    If totalFiles > maxFiles Then totalFiles = maxFiles
    
    ' Второй проход: собираем имена файлов в массив
    ReDim fileNames(1 To totalFiles)
    fileCount = 0
    
    For i = 0 To UBound(folders)
        folderPath = Trim(folders(i))
        
        If fileSystem.FolderExists(folderPath) Then
            Set folder = fileSystem.GetFolder(folderPath)
            
            ' Перебираем все файлы в папке
            Dim file As Object
            For Each file In folder.Files
                fileCount = fileCount + 1
                fileNames(fileCount) = file.Name
                
                ' Проверяем лимит
                If fileCount >= totalFiles Then Exit For
            Next file
            
            ' Очищаем объект файла после каждой папки
            Set file = Nothing
        Else
            ' Если папка не существует, выводим предупреждение
            MsgBox "Предупреждение: Папка не существует - " & folderPath, vbExclamation
        End If
        
        ' Выходим если достигли лимита
        If fileCount >= totalFiles Then Exit For
    Next i
    
    ' ОПТИМИЗАЦИЯ: Вставляем все данные за одну операцию
    If fileCount > 0 Then
        wsTarget.Range(wsTarget.Cells(startRow, targetCol), _
                      wsTarget.Cells(startRow + fileCount - 1, targetCol)).value = _
                      Application.WorksheetFunction.Transpose(fileNames)
    End If
    
    ' УПРОЩЕННОЕ СООБЩЕНИЕ О РЕЗУЛЬТАТАХ
    Dim message As String
    message = "Операция завершена успешно!" & vbNewLine & _
              "Скопировано названий файлов: " & fileCount
    
    If fileCount < totalFiles Then
        message = message & vbNewLine & "Внимание: Вставлены не все файлы из-за ограничения Excel!"
    End If
    
    MsgBox message, vbInformation

Cleanup:
    ' ВОССТАНАВЛИВАЕМ НАСТРОЙКИ EXCEL И ОЧИЩАЕМ ПАМЯТЬ
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.CutCopyMode = False
    
    ' ПОЛНАЯ ОЧИСТКА ОБЪЕКТОВ И ПАМЯТИ
    Set fileSystem = Nothing
    Set folder = Nothing
    Set file = Nothing
    Set wsSettings = Nothing
    Set wsTarget = Nothing
    Erase fileNames
    Erase folders
    Exit Sub

ErrorHandler:
    MsgBox "Произошла ошибка при копировании имен файлов: " & Err.Description & vbNewLine & _
           "Номер ошибки: " & Err.Number & vbNewLine & _
           "Папка: " & folderPath, vbCritical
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

' Функция для показа модального окна с настройками копирования файлов
Function ShowCopySettingsConfirmation(folderPaths As String, targetColRef As String, startRow As Integer) As Boolean
    Dim message As String
    Dim response As VbMsgBoxResult
    
    ' Формируем сообщение с текущими настройками
    message = "Проверьте настройки копирования имен файлов:" & vbCrLf & vbCrLf
    
    ' Путь к папкам (обрезаем если слишком длинный)
    If Len(folderPaths) > 100 Then
        message = message & "ПУТЬ К ПАПКАМ: " & vbCrLf & Left(folderPaths, 200) & "..." & vbCrLf & vbCrLf
    Else
        message = message & "ПУТЬ К ПАПКАМ: " & vbCrLf & folderPaths & vbCrLf & vbCrLf
    End If
    
    ' Столбец для вставки
    message = message & "- Столбец для вставки: " & targetColRef & vbCrLf
    
    ' Номер строки для начала вставки
    message = message & "- Номер строки, с которой начинать вставку: " & startRow & vbCrLf
    
    message = message & vbCrLf & "Начать копирование имен файлов с указанными настройками?"
    
    ' Показываем модальное окно с кнопками Да/Нет
    response = MsgBox(message, vbQuestion + vbYesNo + vbDefaultButton1, "Подтверждение настроек копирования названия файлов")
    
    ' Возвращаем True если пользователь нажал "Да"
    ShowCopySettingsConfirmation = (response = vbYes)
End Function

