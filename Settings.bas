Attribute VB_Name = "Settings"
Option Explicit

Public Const SHEET_NAME As String = "Настройки"
Public Const VALUE_YES As String = "ДА"
Public Const VALUE_NO As String = "НЕТ"
Public Const ALL_ROWS As String = "все"

' CopyData
Public Const COPY_SOURCE_FILE As String = "B2"
Public Const COPY_SOURCE_SHEET As String = "B3"
Public Const COPY_SOURCE_KEY As String = "B4"
Public Const COPY_SOURCE_START_ROW As String = "B5"
Public Const COPY_SOURCE_COLUMNS As String = "B6"
Public Const COPY_TARGET_SHEET As String = "B7"
Public Const COPY_TARGET_KEY As String = "B8"
Public Const COPY_TARGET_START_ROW As String = "B9"
Public Const COPY_TARGET_COLUMNS As String = "B10"

' InsertData
Public Const INSERT_SOURCE_FILE As String = "B14"
Public Const INSERT_SOURCE_SHEET As String = "B15"
Public Const INSERT_SOURCE_COLUMNS As String = "B16"
Public Const INSERT_SOURCE_ROWS As String = "B17"
Public Const INSERT_TARGET_SHEET As String = "B18"
Public Const INSERT_TARGET_COLUMNS As String = "B19"
Public Const INSERT_TARGET_ROWS As String = "B20"

' AnalyzeData
Public Const ANALYZE_DELETE_COLUMN As String = "B24"
Public Const ANALYZE_MERGE_COLUMN As String = "B25"
Public Const ANALYZE_SPLIT_COLUMN As String = "B26"
Public Const ANALYZE_CLEAN_COLUMN As String = "B27"

' CompareData
Public Const COMPARE_COLUMNS As String = "B31"
Public Const COMPARE_PARTIAL As String = "B32"
Public Const COMPARE_DELETE_UNMATCHED As String = "B33"
Public Const COMPARE_HIGHLIGHT_MATCHES As String = "B34"

' CopyFileNames
Public Const FILENAMES_FOLDERS As String = "B38"
Public Const FILENAMES_TARGET_COLUMN As String = "B39"
Public Const FILENAMES_START_ROW As String = "B40"

' InsertDataFromFiles
Public Const FILES_SOURCE_FOLDER As String = "B44"
Public Const FILES_SOURCE_SHEET As String = "B45"
Public Const FILES_SOURCE_COLUMNS As String = "B46"
Public Const FILES_COPY_ROWS As String = "B47"
Public Const FILES_SOURCE_START_ROWS As String = "B48"
Public Const FILES_TARGET_SHEET As String = "B49"
Public Const FILES_TARGET_COLUMNS As String = "B50"
Public Const FILES_TARGET_START_ROWS As String = "B51"

' При разбивке допускаются и латинские обозначения, при извлечении нужны заглавные русские буквы.
Public Const SPLIT_NUMBER_PATTERN As String = "[А-Яа-яA-Za-z0-9]+\.[0-9]+\.[0-9]+(-[0-9]{1,3})?"
Public Const PRODUCT_NUMBER_PATTERN As String = "[А-Я]{2,4}\.\d{2,6}\.\d{2,6}(-\d{1,3})?"
Public Const NAME_PREFIX_PATTERN As String = "^\d+\)\s"

' Группы для NamesAndNumbersParse: префикс, номер, суффикс и необязательное исполнение.
Public Const PARSED_NUMBER_PATTERN As String = "([A-ZА-Я]{4})\.(\d+)\.([^-\s]+)(?:-(\d+))?"
