'==========================================================================
' MK_VTP_main - генератор маршрутных карт (МК) по пронормированному ВТП
'
' Создан на основе MK_main.bas и VTP_main.bas. Источник здесь - не выгрузка
' PLM, а готовая ведомость ВТП, в которой нормировщик проставил трудоемкость
' операций в столбце AR. Выгрузка, "Хранилище" и лист "Настройки" не нужны:
' оба файла выбираются в форме.
'
' Запуск - Sub MK_VTP. Открывается окно UserForm_MK_VTP:
'   - "Децимальный номер КД" - номер составной части, по нему в ВТП
'     ищется позиция
'   - флажок "Все позиции ВТП" - номер не используется, МК формируется
'     на каждую позицию ВТП
'   - "Файл ВТП" - книга ВТП, открывается только для чтения
'   - "Файл шаблона МК" - Template.xlsx, тот же, что у MK_main
' Папку сохранения макрос спрашивает после формы, один раз на запуск.
'
' ОТКУДА БЕРУТСЯ ДАННЫЕ - книга ВТП, листы со второго:
'   Лист позиции узнается по A19 = "С":
'     S19              - децимальный номер КД составной части, ключ поиска
'     I19              - наименование составной части
'     I21, I23 ... I49 - номера операций, J - наименования, AR - нормы
'   Лист-продолжение узнается по A19 = "Ш": операции с I19 по I49.
'   Операции позиции - лист позиции плюс все продолжения за ним до
'   следующего листа с "С" или до конца книги.
'
' КУДА ПИШУТСЯ - новая книга из шаблона:
'   Титульный лист (первый):
'     Q10          - децимальный номер КД
'     M13          - наименование составной части
'     AL8          - "Листов", общее количество листов
'     Фраза "СБОРОЧНАЯ ЕДИНИЦА" в бланке заменяется наименованием, как
'     в MK_main и VTP_main.
'     AI10, AM19, D10, D11, D13, D14 и B19..B49 НЕ заполняются.
'   Страницы (второй лист шаблона и его копии):
'     AC10         - децимальный номер КД
'     AS8          - "Лист", номер листа
'     Строки 19, 21 ... 49 - операции, 16 на лист:
'       A          - служебный индекс ЕСТД "А"
'       I          - номер операции как в ВТП
'       J          - наименование операции
'       AR         - норма как в ВТП: значение и формат ячейки
'     AN10 НЕ заполняется.
'   Все листы шаблона после страниц ("Шаблон", "Операции", "Текст" и любые
'   другие) удаляются из готовой МК.
'
' ПРАВИЛА:
'   - операция с "-" в AR (не выполняется) в МК не переносится; остальные,
'     включая "0,00" и пустую норму, переносятся с номером как в ВТП,
'     без перенумерации
'   - позиция, у которой после отбора не осталось ни одной операции,
'     пропускается молча: файл не создается, сообщений нет
'   - номер, которого в ВТП нет, тоже пропускается молча
'   - имя файла: "<номер КД> <наименование>.xlsx"; "/" заменяется на " . ",
'     как в MK_main, прочие недопустимые символы убираются
'
' ТРЕБОВАНИЯ К ШАБЛОНУ: первый лист - титульный, второй - заготовка
' страницы с разметкой формы МК. Остальные листы могут быть любыми.
'
' Переменные уровня модуля объявлены Private, у процедур свои имена, чтобы
' модуль мог сосуществовать с MK_main и VTP_main в одном проекте.
'==========================================================================
Option Explicit

'--------------------------------------------------------------------------
' ШАБЛОН МК ПО УМОЛЧАНИЮ - МЕНЯТЬ ЗДЕСЬ.
' Полный путь вместе с именем файла, например:
'   Public Const TEMPLATE_DEFAULT As String = "P:\Папка\Template.xlsx"
' Подставляется в поле "Файл шаблона МК" при открытии формы, если файл
' существует. Выбрать другой файл можно кнопкой. Пусто - поле пустое.
'--------------------------------------------------------------------------
Public Const TEMPLATE_DEFAULT As String = "P:\20016000 Технологический отдел\_Списки КД и ТД\Template.xlsx"

'Данные, снятые с формы. Форма заполняет их, выставляет Form_OK и
'прячется; дальше работает модуль. Form_OK = False - отмена или закрытие
'окна крестиком, ничего не делается.
Public Form_OK As Boolean
Public Form_KD As String          'Децимальный номер КД из поля формы
Public Form_All As Boolean        'Флажок "Все позиции ВТП"
Public Form_VTP As String         'Полный путь к книге ВТП
Public Form_Template As String    'Полный путь к шаблону МК

'Служебный индекс в A19 листа ВТП
Private Const INDEX_PART As String = "С"    'Лист позиции
Private Const INDEX_OPS As String = "Ш"     'Лист-продолжение операций

'Служебный индекс строки операции в МК
Private Const INDEX_OP As String = "А"

'Отметка в AR ВТП, с которой операция в МК не идет
Private Const NORM_SKIP As String = "-"

'Фраза бланка титульного листа, заменяемая наименованием
Private Const PHRASE_SB As String = "СБОРОЧНАЯ ЕДИНИЦА"

'Разметка ВТП - источник
Private Const VTP_ROW_PART As Long = 19        'Строка составной части
Private Const VTP_ROW_OP_FIRST As Long = 21    'Первая операция на листе позиции
Private Const VTP_ROW_OP_CONT As Long = 19     'Первая операция на листе-продолжении
Private Const VTP_ROW_LAST As Long = 49        'Последняя строка бланка
Private Const VTP_ROW_STEP As Long = 2         'Записи идут через строку
Private Const VTP_COL_INDEX As Integer = 1     'A  - служебный индекс
Private Const VTP_COL_NAME As Integer = 9      'I  - наименование составной части (строка 19)
Private Const VTP_COL_KD As Integer = 19       'S  - децимальный номер КД (строка 19)
Private Const VTP_COL_OP_NUM As Integer = 9    'I  - номер операции
Private Const VTP_COL_OP_NAME As Integer = 10  'J  - наименование операции
Private Const VTP_COL_NORM As Integer = 44     'AR - норма

'Разметка МК - результат
Private Const MK_ROW_FIRST As Long = 19        'Первая операция на странице
Private Const MK_ROW_LAST As Long = 49         'Последняя строка бланка
Private Const MK_ROW_STEP As Long = 2          'Записи идут через строку
Private Const MK_COL_INDEX As Integer = 1      'A  - служебный индекс
Private Const MK_COL_OP_NUM As Integer = 9     'I  - номер операции
Private Const MK_COL_OP_NAME As Integer = 10   'J  - наименование операции
Private Const MK_COL_NORM As Integer = 44      'AR - норма

'В бланке страницы строка может быть объединена под текст: перед записью
'она расцепляется в границах B:AO, как это делает MK_main
Private Const MK_COL_UNMERGE_FIRST As Integer = 2   'B
Private Const MK_COL_UNMERGE_LAST As Integer = 41   'AO

'Операций на страницу: строки 19..49 через одну
Private Const OPS_PER_PAGE As Long = (MK_ROW_LAST - MK_ROW_FIRST) \ MK_ROW_STEP + 1

'Ячейки МК
Private Const CELL_T_KD As String = "Q10"       'Титульный: номер КД
Private Const CELL_T_NAME As String = "M13"     'Титульный: наименование
Private Const CELL_T_SHEETS As String = "AL8"   'Титульный: "Листов"
Private Const CELL_P_KD As String = "AC10"      'Страница: номер КД
Private Const CELL_P_NUM As String = "AS8"      'Страница: "Лист"

Private strFolder As String       'Папка сохранения, одна на запуск
Private wbMK As Workbook          'Формируемая МК - закрывается при ошибке

'Точка входа: окно, затем формирование
Sub MK_VTP()
Call Reset_Form_Data

UserForm_MK_VTP.Show

If Form_OK Then Call Generate

Unload UserForm_MK_VTP

Call Reset_Form_Data
End Sub

Private Sub Reset_Form_Data()
Form_OK = False
Form_KD = ""
Form_All = False
Form_VTP = ""
Form_Template = ""
End Sub

'Формирование по данным формы. ВТП открывается один раз, позиции
'перебираются в порядке листов. В одиночном режиме МК делается по первой
'позиции с введенным номером, в пакетном - по каждой.
Private Sub Generate()
Dim wbVTP As Workbook
Dim was_open As Boolean
Dim calc_prev As XlCalculation
Dim pos_kd() As String              'Номера КД позиций
Dim pos_name() As String            'Наименования позиций
Dim pos_sheet() As Long             'Индекс листа, с которого начинается позиция
Dim pos_count As Long
Dim p As Long
Dim op_num() As String              'Номера операций: 005, 010, ...
Dim op_name() As String             'Наименования операций
Dim op_norm() As Variant            'Нормы: значения ячеек AR
Dim op_fmt() As String              'Нормы: форматы ячеек AR
Dim ops_count As Long
Dim err_text As String

strFolder = ""
Set wbMK = Nothing

On Error GoTo Fail

Set wbVTP = Open_ReadOnly(Form_VTP, was_open)

calc_prev = Application.Calculation

Application.EnableEvents = False
Application.ScreenUpdating = False
Application.Calculation = xlCalculationManual

Call Collect_Positions(wbVTP, pos_kd, pos_name, pos_sheet, pos_count)

For p = 1 To pos_count

    If Form_All Or StrComp(pos_kd(p), Form_KD, vbTextCompare) = 0 Then

        Call Read_Operations(wbVTP, pos_sheet(p), op_num, op_name, op_norm, op_fmt, ops_count)

        'Без операций документа не будет - позиция молча пропускается
        If ops_count > 0 Then
            'Отказ от выбора папки прерывает и весь пакет
            If Not Make_One_MK(pos_kd(p), pos_name(p), op_num, op_name, op_norm, op_fmt, ops_count) Then Exit For
        End If

        If Not Form_All Then Exit For
    End If

Next p

Finish:
On Error Resume Next

'Недописанная МК остается только после ошибки - закрыть без сохранения
If Not wbMK Is Nothing Then
    Application.DisplayAlerts = False
    wbMK.Close SaveChanges:=False
    Set wbMK = Nothing
End If

'Закрываем только то, что открыли сами
If Not wbVTP Is Nothing Then
    If Not was_open Then wbVTP.Close SaveChanges:=False
End If
Set wbVTP = Nothing

strFolder = ""
Application.DisplayAlerts = True
If calc_prev <> 0 Then Application.Calculation = calc_prev
Application.ScreenUpdating = True
Application.EnableEvents = True
On Error GoTo 0
Exit Sub

Fail:
'Состояние Excel возвращается в Finish - иначе после ошибки Excel остался бы
'с выключенными событиями и ручным пересчетом, как это бывает у MK_main
err_text = "Ошибка " & Err.Number & ": " & Err.Description
MsgBox err_text, vbCritical, "МК из ВТП"
Resume Finish
End Sub

'Открыть ВТП только для чтения. Если книга с таким именем уже открыта в
'этом экземпляре Excel, берется она: закрывать ее в конце нельзя,
'потерялись бы правки пользователя, поэтому наружу отдается was_open.
Private Function Open_ReadOnly(ByVal path As String, ByRef was_open As Boolean) As Workbook
Dim wb As Workbook

'Книги нет в коллекции - это ошибка 9, ее и гасим. Err.Clear обязателен:
'On Error GoTo 0 снимает обработчик, но номер ошибки не сбрасывает.
On Error Resume Next
Set wb = Application.Workbooks(File_Name_Of(path))
Err.Clear
On Error GoTo 0

was_open = Not wb Is Nothing

If Not was_open Then
    Set wb = Workbooks.Open(fileName:=path, ReadOnly:=True, UpdateLinks:=0)
End If

Set Open_ReadOnly = wb
End Function

'Собрать позиции ВТП: листы со второго, у которых A19 = "С". Для каждой -
'номер КД из S19, наименование из I19 и индекс листа, с которого начинаются
'ее операции. Порядок - как в книге.
'Лист с "С", но пустым S19 позицией не считается: без обозначения нечего
'искать и не из чего собрать имя файла.
Private Sub Collect_Positions(wb As Workbook, pos_kd() As String, pos_name() As String, _
                              pos_sheet() As Long, pos_count As Long)
Dim i As Long
Dim ws As Worksheet
Dim kd As String

pos_count = 0

For i = 2 To wb.Worksheets.count

    Set ws = wb.Worksheets(i)

    If Cell_Text(ws.Cells(VTP_ROW_PART, VTP_COL_INDEX)) = INDEX_PART Then

        kd = Cell_Text(ws.Cells(VTP_ROW_PART, VTP_COL_KD))

        If kd <> "" Then
            pos_count = pos_count + 1
            ReDim Preserve pos_kd(1 To pos_count)
            ReDim Preserve pos_name(1 To pos_count)
            ReDim Preserve pos_sheet(1 To pos_count)
            pos_kd(pos_count) = kd
            pos_name(pos_count) = Cell_Text(ws.Cells(VTP_ROW_PART, VTP_COL_NAME))
            pos_sheet(pos_count) = i
        End If

    End If

Next i

Set ws = Nothing
End Sub

'Прочитать операции позиции: лист позиции со строки 21, затем все
'листы-продолжения (A19 = "Ш") со строки 19 - до следующего листа позиции
'или конца книги. Пустые строки бланка пропускаются.
'Операции с "-" в AR отбрасываются здесь же: в МК они не идут.
'Норма берется значением вместе с форматом ячейки - в МК она должна
'выглядеть так же, как в ВТП.
Private Sub Read_Operations(wb As Workbook, first_sheet As Long, _
                            op_num() As String, op_name() As String, _
                            op_norm() As Variant, op_fmt() As String, ops_count As Long)
Dim i As Long
Dim ws As Worksheet
Dim r As Long
Dim r_first As Long
Dim num As String
Dim nm As String

ops_count = 0

For i = first_sheet To wb.Worksheets.count

    Set ws = wb.Worksheets(i)

    If i = first_sheet Then
        r_first = VTP_ROW_OP_FIRST
    Else
        'Продолжение - только лист с "Ш" в строке 19; любой другой лист
        'заканчивает позицию
        If Cell_Text(ws.Cells(VTP_ROW_PART, VTP_COL_INDEX)) <> INDEX_OPS Then Exit For
        r_first = VTP_ROW_OP_CONT
    End If

    For r = r_first To VTP_ROW_LAST Step VTP_ROW_STEP

        num = Cell_Text(ws.Cells(r, VTP_COL_OP_NUM))
        nm = Cell_Text(ws.Cells(r, VTP_COL_OP_NAME))

        If num <> "" Or nm <> "" Then
            If Cell_Text(ws.Cells(r, VTP_COL_NORM)) <> NORM_SKIP Then
                ops_count = ops_count + 1
                ReDim Preserve op_num(1 To ops_count)
                ReDim Preserve op_name(1 To ops_count)
                ReDim Preserve op_norm(1 To ops_count)
                ReDim Preserve op_fmt(1 To ops_count)
                op_num(ops_count) = num
                op_name(ops_count) = nm
                op_norm(ops_count) = ws.Cells(r, VTP_COL_NORM).value
                op_fmt(ops_count) = ws.Cells(r, VTP_COL_NORM).NumberFormat
            End If
        End If

    Next r

Next i

Set ws = Nothing
End Sub

'Сформировать одну МК: книга из шаблона, титульный лист, страницы операций,
'удаление служебных листов, нумерация, сохранение.
'Возвращает False, если пользователь отказался от выбора папки.
Private Function Make_One_MK(kd As String, nm As String, _
                             op_num() As String, op_name() As String, _
                             op_norm() As Variant, op_fmt() As String, ops_count As Long) As Boolean
Dim file_name As String
Dim pages As Long
Dim i As Long
Dim page As Long
Dim r As Long
Dim op As Long
Dim ws As Worksheet

Make_One_MK = False

'Папка спрашивается один раз на запуск
If strFolder = "" Then
    If Not Ask_Folder() Then Exit Function
End If

file_name = Safe_File_Name(Trim(kd & " " & nm)) & ".xlsx"

Set wbMK = Workbooks.Add(Form_Template)

'Титульный лист. Замена фразы бланка идет по части строки и без учета
'регистра - как в обоих генераторах
With wbMK.Worksheets(1)
    .Range(CELL_T_KD).value = kd
    .Range(CELL_T_NAME).value = nm
    .Cells.Replace What:=PHRASE_SB, Replacement:=nm, LookAt:=xlPart, _
                   SearchOrder:=xlByRows, MatchCase:=False, _
                   SearchFormat:=False, ReplaceFormat:=False
End With

Call Fix_Sheet_State(wbMK)

'Страницы: второй лист шаблона - первая, остальные - его копии
pages = (ops_count + OPS_PER_PAGE - 1) \ OPS_PER_PAGE
If pages < 1 Then pages = 1

For i = 2 To pages
    wbMK.Worksheets(2).Copy After:=wbMK.Worksheets(i)
Next i

op = 1

For page = 1 To pages

    Set ws = wbMK.Worksheets(page + 1)
    ws.Range(CELL_P_KD).value = kd

    r = MK_ROW_FIRST

    Do While op <= ops_count And r <= MK_ROW_LAST
        Call Write_Operation(ws, r, op_num(op), op_name(op), op_norm(op), op_fmt(op))
        r = r + MK_ROW_STEP
        op = op + 1
    Loop

Next page

'Служебные листы шаблона - все, что осталось после страниц
Application.DisplayAlerts = False
For i = wbMK.Worksheets.count To pages + 2 Step -1
    wbMK.Worksheets(i).Delete
Next i
Application.DisplayAlerts = True

'Нумерация - как в MK_main: AL8 титульного "Листов", AS8 каждого "Лист".
'Заодно листы переименовываются в "2", "3" ... - иначе копии остались бы
'с именами вида "2 (2)"
wbMK.Worksheets(1).Range(CELL_T_SHEETS).value = wbMK.Worksheets.count

For i = 2 To wbMK.Worksheets.count
    wbMK.Worksheets(i).Range(CELL_P_NUM).value = i
    wbMK.Worksheets(i).Name = CStr(i)
Next i

wbMK.Worksheets(1).Activate

'Формат задан явно: имя оканчивается на .xlsx, и книга должна сохраниться
'именно так, какой бы формат ни стоял у пользователя по умолчанию
Application.DisplayAlerts = False
wbMK.SaveAs fileName:=strFolder & "\" & file_name, FileFormat:=xlOpenXMLWorkbook
Application.DisplayAlerts = True

wbMK.Close SaveChanges:=False
Set wbMK = Nothing
Set ws = Nothing

Make_One_MK = True
End Function

'Одна операция в строку страницы. Строка расцепляется в границах B:AO, как
'в MK_main: в бланке она может быть объединена под текст, и запись в I и J
'по отдельности упала бы на объединенной ячейке.
Private Sub Write_Operation(ws As Worksheet, r As Long, num As String, nm As String, _
                            norm As Variant, fmt As String)
With ws
    .Range(.Cells(r, MK_COL_UNMERGE_FIRST), .Cells(r, MK_COL_UNMERGE_LAST)).UnMerge

    .Cells(r, MK_COL_INDEX).value = INDEX_OP

    'Текстовый формат, иначе Excel превратит "005" в число 5
    .Cells(r, MK_COL_OP_NUM).NumberFormat = "@"
    .Cells(r, MK_COL_OP_NUM).value = num
    .Cells(r, MK_COL_OP_NUM).HorizontalAlignment = xlCenter

    .Cells(r, MK_COL_OP_NAME).value = nm

    'Норма - как в ВТП: сначала формат, потом значение
    .Cells(r, MK_COL_NORM).NumberFormat = fmt
    .Cells(r, MK_COL_NORM).value = norm
End With
End Sub

'"Фиксация состояния" - перенесено из MK_main и VTP_main без изменений:
'копия второго листа создается и тут же удаляется. Что именно это лечит,
'по коду установить нельзя; оба генератора делают так перед размножением
'листа, поэтому прием сохранен.
Private Sub Fix_Sheet_State(wb As Workbook)
Dim fixSheet As Worksheet
Dim copySheet As Worksheet

On Error Resume Next
Set fixSheet = wb.Worksheets(2)
If Not fixSheet Is Nothing Then
    fixSheet.Copy After:=fixSheet
    If Err.Number = 0 Then
        Set copySheet = ActiveSheet
        If Not copySheet Is Nothing Then
            If copySheet.Name <> fixSheet.Name Then
                Application.DisplayAlerts = False
                copySheet.Delete
                Application.DisplayAlerts = True
            End If
        End If
    End If
End If
Err.Clear
On Error GoTo 0
DoEvents

Set copySheet = Nothing
Set fixSheet = Nothing
End Sub

'Окно выбора папки. Результат - в strFolder; False, если окно закрыли
Private Function Ask_Folder() As Boolean
Dim dlg As Object

Set dlg = Application.FileDialog(msoFileDialogFolderPicker)

With dlg
    .title = "Выберите директорию"
    .AllowMultiSelect = False
    If .Show = -1 Then strFolder = .SelectedItems(1)
End With

Set dlg = Nothing

Ask_Folder = (strFolder <> "")
End Function

'Имя файла из номера и наименования. "/" заменяется на " . ", как в MK_main
'и VTP_main; кавычки и прочие недопустимые для имени файла символы
'убираются.
Private Function Safe_File_Name(ByVal s As String) As String
Dim bad As Variant
Dim i As Long

s = Replace(s, "/", " . ")

bad = Array(Chr(34), "\", ":", "*", "?", "<", ">", "|")

For i = LBound(bad) To UBound(bad)
    s = Replace(s, bad(i), "")
Next i

Safe_File_Name = Trim(s)
End Function

'Текст ячейки: пусто для ошибок вроде #Н/Д, иначе значение строкой без
'пробелов по краям. Берется Value, а не Text: Text дал бы решетки вместо
'числа в узком столбце.
Private Function Cell_Text(c As Range) As String
Dim v As Variant

v = c.value

If IsError(v) Then
    Cell_Text = ""
Else
    Cell_Text = Trim(CStr(v))
End If
End Function

'Имя файла из полного пути - после последнего разделителя
Private Function File_Name_Of(ByVal path As String) As String
Dim pos As Long

pos = InStrRev(path, "\")
If pos = 0 Then pos = InStrRev(path, "/")

File_Name_Of = Mid(path, pos + 1)
End Function

'Есть ли файл. Сначала FileSystemObject, потом Dir: на сетевой папке без
'права на просмотр содержимого Dir возвращает пусто даже для существующего
'файла, а FileExists спрашивает атрибуты конкретного файла (см. VTP_main).
'Public - вызывается из формы при проверке полей.
Public Function File_Exists(ByVal path As String) As Boolean
Dim fso As Object

File_Exists = False

If Trim(path) = "" Then Exit Function

On Error Resume Next
Err.Clear

Set fso = CreateObject("Scripting.FileSystemObject")

If Not fso Is Nothing Then File_Exists = fso.FileExists(path)

If Not File_Exists Then File_Exists = (Dir(path, vbNormal + vbHidden + vbReadOnly) <> "")

Err.Clear
On Error GoTo 0

Set fso = Nothing
End Function

