Option Explicit

' Альтернативный сборщик перечня приложений.
' Самостоятельный модуль: сохраняет разделы по пути к файлу
' и рассчитывает количество страниц для Word, Excel и PDF.

Private Const MAX_FOLDER_DEPTH As Long = 3
Private Const FIRST_DATA_ROW As Long = 2

Public Sub CreateMultiFolderApplicationsListAlternative()

    Dim fd As FileDialog
    Dim ws As Worksheet
    Dim rootPath As Variant
    Dim firstFolderName As String
    Dim rowNum As Long
    Dim lastRow As Long
    Dim i As Long
    Dim sortKey As String
    Dim obj As String
    Dim appNum As String
    Dim category As Long
    Dim sectionValues As Object
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldStatusBar As Variant
    Dim errorText As String
    Dim processedCount As Long

    On Error GoTo ErrorHandler

    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldStatusBar = Application.StatusBar

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)

    With fd
        .Title = "Выберите папки для сбора приложений"
        .AllowMultiSelect = True

        If .Show <> -1 Then Exit Sub
        If .SelectedItems.Count = 0 Then Exit Sub

        firstFolderName = GetFolderName(.SelectedItems(1))
    End With

    Set ws = GetOrPrepareSheet(firstFolderName)
    If ws Is Nothing Then Exit Sub

    Set sectionValues = CreateObject("Scripting.Dictionary")
    sectionValues.CompareMode = vbTextCompare

    SaveExistingSections ws, sectionValues

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.StatusBar = "Подготовка таблицы..."

    ws.Cells.Clear
    WriteHeaders ws

    rowNum = FIRST_DATA_ROW

    For Each rootPath In fd.SelectedItems

        Application.StatusBar = "Обработка папки: " & CStr(rootPath)

        ScanFolderRecursive _
            CStr(rootPath), CStr(rootPath), 0, ws, rowNum

    Next rootPath

    processedCount = rowNum - FIRST_DATA_ROW
    lastRow = rowNum - 1

    If lastRow >= FIRST_DATA_ROW Then

        ws.Cells(1, 11).Value = "Временный ключ"

        For i = FIRST_DATA_ROW To lastRow

            obj = CStr(ws.Cells(i, 2).Value)
            appNum = CStr(ws.Cells(i, 3).Value)

            If IsMainReport(CStr(ws.Cells(i, 4).Value)) Then
                category = 0
            ElseIf Len(appNum) > 0 Then
                category = 1
            Else
                category = 2
            End If

            sortKey = UCase$(obj) & "~" & _
                      CStr(category) & "~" & _
                      Format$(Val(appNum), "000000") & "~" & _
                      Format$(i, "000000000")

            ws.Cells(i, 11).Value = sortKey

        Next i

        With ws.Sort

            .SortFields.Clear

            .SortFields.Add _
                Key:=ws.Range("K2:K" & lastRow), _
                SortOn:=xlSortOnValues, _
                Order:=xlAscending, _
                DataOption:=xlSortNormal

            .SetRange ws.Range("A1:K" & lastRow)
            .Header = xlYes
            .MatchCase = False
            .Orientation = xlTopToBottom
            .Apply

        End With

        ws.Columns(11).ClearContents

        For i = FIRST_DATA_ROW To lastRow
            ws.Cells(i, 1).Value = i - 1
        Next i

        RestoreExistingSections ws, sectionValues, lastRow
        FillLookupFormulas ws, lastRow

    End If

    FormatResultSheet ws, lastRow

    Application.StatusBar = oldStatusBar
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEnableEvents

    MsgBox "Сбор приложений завершён." & vbCrLf & _
           "Обработано файлов: " & processedCount, _
           vbInformation, "Сбор приложений"

    Exit Sub

ErrorHandler:

    errorText = Err.Description

    On Error Resume Next
    Application.StatusBar = oldStatusBar
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEnableEvents
    On Error GoTo 0

    MsgBox "Ошибка при сборе приложений:" & vbCrLf & _
           errorText, vbExclamation, "Сбор приложений"

End Sub


' ============================================================
' ЗАГОЛОВКИ
' ============================================================

Private Sub WriteHeaders(ByVal ws As Worksheet)

    Dim headers As Variant
    Dim i As Long

    headers = Array( _
        "№ п/п", _
        "Объект", _
        "№ Прил.", _
        "Наименование", _
        "Отдел", _
        "Ответственный", _
        "Ссылка на файл", _
        "Раздел", _
        "Стр. отчёта", _
        "Кол-во страниц")

    For i = LBound(headers) To UBound(headers)
        ws.Cells(1, i + 1).Value = headers(i)
    Next i

End Sub


' ============================================================
' СОХРАНЕНИЕ И ВОССТАНОВЛЕНИЕ РАЗДЕЛОВ
' ============================================================

Private Sub SaveExistingSections( _
    ByVal ws As Worksheet, _
    ByVal sectionValues As Object)

    Dim lastRow As Long
    Dim i As Long
    Dim filePath As String
    Dim sectionName As String

    lastRow = ws.Cells(ws.Rows.Count, 7).End(xlUp).Row

    If lastRow < FIRST_DATA_ROW Then Exit Sub

    For i = FIRST_DATA_ROW To lastRow

        filePath = GetHyperlinkAddress(ws.Cells(i, 7))
        sectionName = CStr(ws.Cells(i, 8).Value)

        If Len(filePath) > 0 And Len(sectionName) > 0 Then
            sectionValues(NormalizePath(filePath)) = sectionName
        End If

    Next i

End Sub


Private Sub RestoreExistingSections( _
    ByVal ws As Worksheet, _
    ByVal sectionValues As Object, _
    ByVal lastRow As Long)

    Dim i As Long
    Dim filePath As String
    Dim pathKey As String

    If sectionValues Is Nothing Then Exit Sub
    If sectionValues.Count = 0 Then Exit Sub

    For i = FIRST_DATA_ROW To lastRow

        filePath = GetHyperlinkAddress(ws.Cells(i, 7))

        If Len(filePath) > 0 Then

            pathKey = NormalizePath(filePath)

            If sectionValues.Exists(pathKey) Then
                ws.Cells(i, 8).Value = sectionValues(pathKey)
            End If

        End If

    Next i

End Sub


Private Function GetHyperlinkAddress(ByVal targetCell As Range) As String

    On Error GoTo NoLink

    If targetCell.Hyperlinks.Count > 0 Then
        GetHyperlinkAddress = targetCell.Hyperlinks(1).Address
    Else
        GetHyperlinkAddress = ""
    End If

    Exit Function

NoLink:
    GetHyperlinkAddress = ""

End Function


Private Function NormalizePath(ByVal filePath As String) As String

    NormalizePath = LCase$(Replace(Trim$(filePath), "/", "\"))

End Function


' ============================================================
' ЛИСТ РЕЗУЛЬТАТА
' ============================================================

Private Function GetOrPrepareSheet( _
    ByVal requestedName As String) As Worksheet

    Dim ws As Worksheet
    Dim sheetName As String
    Dim answer As VbMsgBoxResult

    sheetName = CleanSheetName(requestedName)

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If Not ws Is Nothing Then

        If Application.WorksheetFunction.CountA(ws.Cells) > 0 Then

            answer = MsgBox( _
                "Лист """ & sheetName & """ уже содержит данные." & _
                vbCrLf & _
                "Обновить перечень? Заполненные вручную разделы " & _
                "будут сохранены, если для файла найдётся совпадение по пути.", _
                vbYesNo + vbQuestion, "Подтверждение")

            If answer <> vbYes Then
                Set GetOrPrepareSheet = Nothing
                Exit Function
            End If

        End If

        Set GetOrPrepareSheet = ws
        Exit Function

    End If

    Set ws = ThisWorkbook.Worksheets.Add( _
        After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))

    On Error GoTo RenameError

    ws.Name = sheetName
    Set GetOrPrepareSheet = ws
    Exit Function

RenameError:

    MsgBox "Не удалось создать лист """ & sheetName & """." & _
           vbCrLf & Err.Description, vbExclamation

    Set GetOrPrepareSheet = Nothing

End Function


Private Function CleanSheetName(ByVal value As String) As String

    Dim badChars As Variant
    Dim ch As Variant

    badChars = Array("\", "/", ":", "*", "?", "[", "]")

    For Each ch In badChars
        value = Replace(value, CStr(ch), "_")
    Next ch

    value = Trim$(value)

    If Len(value) = 0 Then value = "Перечень приложений"
    If Len(value) > 31 Then value = Left$(value, 31)

    CleanSheetName = value

End Function


Private Function GetFolderName(ByVal folderPath As String) As String

    Dim p As String

    p = Replace(folderPath, "/", "\")

    If Right$(p, 1) = "\" Then
        p = Left$(p, Len(p) - 1)
    End If

    GetFolderName = Mid$(p, InStrRev(p, "\") + 1)

End Function


' ============================================================
' ОБХОД ПАПОК
' ============================================================

Private Sub ScanFolderRecursive( _
    ByVal folderPath As String, _
    ByVal rootPath As String, _
    ByVal depth As Long, _
    ByVal ws As Worksheet, _
    ByRef rowNum As Long)

    Dim fso As Object
    Dim folder As Object
    Dim subFolder As Object
    Dim file As Object
    Dim ext As String

    On Error GoTo FolderError

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(folderPath)

    For Each file In folder.Files

        If Left$(file.Name, 2) <> "~$" Then

            ext = LCase$(fso.GetExtensionName(file.Name))

            If IsSupportedFile(ext) Then
                ProcessSingleFile file.Path, rootPath, ws, rowNum
                rowNum = rowNum + 1
            End If

        End If

    Next file

    If depth < MAX_FOLDER_DEPTH Then

        For Each subFolder In folder.SubFolders

            ScanFolderRecursive _
                subFolder.Path, rootPath, depth + 1, ws, rowNum

        Next subFolder

    End If

    Exit Sub

FolderError:

    Debug.Print "Не удалось обработать папку: " & folderPath & _
                " | " & Err.Description

    Err.Clear

End Sub


Private Function IsSupportedFile(ByVal ext As String) As Boolean

    Select Case LCase$(ext)

        Case "pdf", "doc", "docx", "xls", "xlsx", "xlsm"
            IsSupportedFile = True

        Case Else
            IsSupportedFile = False

    End Select

End Function


' ============================================================
' ОБРАБОТКА ФАЙЛА
' ============================================================

Private Sub ProcessSingleFile( _
    ByVal filePath As String, _
    ByVal rootPath As String, _
    ByVal ws As Worksheet, _
    ByVal rowNum As Long)

    Dim fso As Object
    Dim fileName As String
    Dim baseName As String
    Dim ext As String
    Dim obj As String
    Dim appNum As String
    Dim title As String
    Dim parsedObject As String

    On Error GoTo FileError

    Set fso = CreateObject("Scripting.FileSystemObject")

    fileName = fso.GetFileName(filePath)
    baseName = fso.GetBaseName(fileName)
    ext = LCase$(fso.GetExtensionName(fileName))

    parsedObject = GetObjectPrefix(baseName)

    If Len(parsedObject) > 0 Then
        obj = parsedObject
    Else
        obj = GetObjectName(filePath, rootPath)
    End If

    If Len(obj) = 0 Then obj = "Не определён"

    appNum = GetApplicationNumber(baseName)
    title = GetApplicationTitle(baseName)

    ws.Cells(rowNum, 1).Value = rowNum - 1
    ws.Cells(rowNum, 2).Value = obj
    ws.Cells(rowNum, 3).Value = appNum
    ws.Cells(rowNum, 4).Value = title

    ws.Cells(rowNum, 5).ClearContents
    ws.Cells(rowNum, 6).ClearContents
    ws.Cells(rowNum, 7).ClearContents

    ws.Hyperlinks.Add _
        Anchor:=ws.Cells(rowNum, 7), _
        Address:=filePath, _
        TextToDisplay:="Открыть файл"

    ws.Cells(rowNum, 8).ClearContents
    ws.Cells(rowNum, 9).ClearContents
    ws.Cells(rowNum, 10).Value = GetPageCount(filePath, ext)

    Exit Sub

FileError:

    Debug.Print "Ошибка файла: " & filePath & _
                " | " & Err.Description

    Err.Clear

End Sub


' ============================================================
' УНИВЕРСАЛЬНОЕ ОПРЕДЕЛЕНИЕ ОБЪЕКТА ПО ИМЕНИ ФАЙЛА
' ============================================================

Private Function GetObjectPrefix(ByVal fileBaseName As String) As String

    Dim re As Object
    Dim matches As Object
    Dim prefix As String

    Set re = CreateObject("VBScript.RegExp")

    With re
        .Global = False
        .IgnoreCase = True
        .Pattern = "^\s*(.+?)\s*[_\- ]+\s*Приложение\b"
    End With

    If re.Test(fileBaseName) Then

        Set matches = re.Execute(fileBaseName)
        prefix = Trim$(matches(0).SubMatches(0))

        GetObjectPrefix = NormalizeObjectName(prefix)

        If Len(GetObjectPrefix) = 0 Then
            GetObjectPrefix = prefix
        End If

    Else

        GetObjectPrefix = ""

    End If

End Function


' ============================================================
' ОПРЕДЕЛЕНИЕ ОБЪЕКТА ПО ПАПКАМ
' ============================================================

Private Function GetObjectName( _
    ByVal filePath As String, _
    ByVal rootPath As String) As String

    Dim fso As Object
    Dim currentPath As String
    Dim root As String
    Dim folderName As String
    Dim obj As String

    Set fso = CreateObject("Scripting.FileSystemObject")

    root = Replace(rootPath, "/", "\")
    If Right$(root, 1) <> "\" Then root = root & "\"

    currentPath = fso.GetParentFolderName(filePath)

    Do While Len(currentPath) > 0

        folderName = fso.GetFolder(currentPath).Name
        obj = NormalizeObjectName(folderName)

        If Len(obj) > 0 Then
            GetObjectName = obj
            Exit Function
        End If

        If StrComp(currentPath, Left$(root, Len(root) - 1), _
                   vbTextCompare) = 0 Then Exit Do

        If Len(currentPath) <= Len(root) Then Exit Do

        currentPath = fso.GetParentFolderName(currentPath)

    Loop

    GetObjectName = ""

End Function


Private Function NormalizeObjectName( _
    ByVal folderName As String) As String

    Dim s As String

    s = UCase$(Trim$(folderName))

    If s = "СМТ" Or Left$(s, 4) = "СМТ_" Or _
       Left$(s, 4) = "СМТ-" Or Left$(s, 4) = "СМТ " Then
        NormalizeObjectName = "СМТ"
        Exit Function
    End If

    If s = "АМТ" Or Left$(s, 4) = "АМТ_" Or _
       Left$(s, 4) = "АМТ-" Or Left$(s, 4) = "АМТ " Then
        NormalizeObjectName = "АМТ"
        Exit Function
    End If

    If s = "КТ" Or Left$(s, 3) = "КТ_" Or _
       Left$(s, 3) = "КТ-" Or Left$(s, 3) = "КТ " Then
        NormalizeObjectName = "КТ"
        Exit Function
    End If

    If s = "КЗТ" Or Left$(s, 4) = "КЗТ_" Or _
       Left$(s, 4) = "КЗТ-" Or Left$(s, 4) = "КЗТ " Then
        NormalizeObjectName = "КЗТ"
        Exit Function
    End If

    If InStr(1, s, "САРАТОВ", vbTextCompare) > 0 Then
        NormalizeObjectName = "Саратов"
        Exit Function
    End If

    If s = "НТУ" Or Left$(s, 4) = "НТУ_" Or _
       Left$(s, 4) = "НТУ-" Or Left$(s, 4) = "НТУ " Then
        NormalizeObjectName = "НТУ"
        Exit Function
    End If

    NormalizeObjectName = ""

End Function


' ============================================================
' НОМЕР ПРИЛОЖЕНИЯ
' ============================================================

Private Function GetApplicationNumber( _
    ByVal fileBaseName As String) As String

    Dim re As Object
    Dim matches As Object

    Set re = CreateObject("VBScript.RegExp")

    With re
        .Global = False
        .IgnoreCase = True
        .Pattern = "Приложени[ея]\s*(№|N|номер)?\s*([0-9]+)"
    End With

    If re.Test(fileBaseName) Then

        Set matches = re.Execute(fileBaseName)
        GetApplicationNumber = matches(0).SubMatches(1)

    Else

        GetApplicationNumber = ""

    End If

End Function


' ============================================================
' НАИМЕНОВАНИЕ ПРИЛОЖЕНИЯ
' ============================================================

Private Function GetApplicationTitle( _
    ByVal fileBaseName As String) As String

    Dim re As Object
    Dim s As String

    s = Trim$(fileBaseName)
    s = RemoveObjectPrefix(s)

    Set re = CreateObject("VBScript.RegExp")

    With re
        .Global = False
        .IgnoreCase = True
        .Pattern = "Приложени[ея]\s*(№|N|номер)?\s*[0-9]+\s*[_\-\s]*"
    End With

    s = re.Replace(s, "")
    s = Replace(s, "_", " ")
    s = Replace(s, "-", " ")
    s = Trim$(s)

    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop

    If Len(s) = 0 Then
        GetApplicationTitle = Trim$(fileBaseName)
    Else
        GetApplicationTitle = s
    End If

End Function


Private Function RemoveObjectPrefix( _
    ByVal fileBaseName As String) As String

    Dim re As Object
    Dim s As String

    s = Trim$(fileBaseName)
    Set re = CreateObject("VBScript.RegExp")

    With re
        .Global = False
        .IgnoreCase = True
        .Pattern = "^(СМТ|АМТ|КЗТ|НТУ|КТ|Саратов)[_\-\s]+"
    End With

    RemoveObjectPrefix = re.Replace(s, "")

End Function


Private Function IsMainReport(ByVal title As String) As Boolean

    IsMainReport = _
        (InStr(1, Trim$(title), "Отчет_", vbTextCompare) = 1)

End Function


' ============================================================
' ФОРМУЛЫ
' ============================================================

Private Sub FillLookupFormulas( _
    ByVal ws As Worksheet, _
    ByVal lastRow As Long)

    Dim i As Long

    For i = FIRST_DATA_ROW To lastRow

        ws.Cells(i, 5).FormulaLocal = _
            "=ЕСЛИ(ИЛИ($D" & i & "=""Отчет_2 кв 2026"";" & _
            "$D" & i & "=""Реестр рисков"");""—"";" & _
            "ЕСЛИОШИБКА(ИНДЕКС(data!$B:$B;" & _
            "ПОИСКПОЗ($D" & i & ";data!$A:$A;0));"""")"

        ws.Cells(i, 6).FormulaLocal = _
            "=ЕСЛИОШИБКА(ИНДЕКС(data!$C:$F;" & _
            "ПОИСКПОЗ($D" & i & ";data!$A:$A;0);" & _
            "ПОИСКПОЗ($B" & i & ";data!$C$1:$F$1;0));"""")"

    Next i

End Sub


' ============================================================
' ПОДСЧЁТ СТРАНИЦ
' ============================================================

Private Function GetPageCount( _
    ByVal filePath As String, _
    ByVal ext As String) As Variant

    Dim wordApp As Object
    Dim wordDoc As Object
    Dim excelApp As Object
    Dim wb As Object
    Dim sh As Object
    Dim total As Long
    Dim pages As Long
    Dim usedRange As Object

    On Error GoTo PageCountError

    Select Case LCase$(ext)

        Case "doc", "docx"

            Set wordApp = CreateObject("Word.Application")
            wordApp.Visible = False

            Set wordDoc = wordApp.Documents.Open( _
                filePath, False, True, False)

            wordDoc.Repaginate
            GetPageCount = wordDoc.ComputeStatistics(2)

            wordDoc.Close False
            wordApp.Quit

            Set wordDoc = Nothing
            Set wordApp = Nothing

        Case "xls", "xlsx", "xlsm"

            Set excelApp = CreateObject("Excel.Application")
            excelApp.Visible = False

            Set wb = excelApp.Workbooks.Open(filePath, 0, True)

            total = 0

            For Each sh In wb.Worksheets

                Set usedRange = sh.UsedRange

                If WorksheetHasData(usedRange) Then

                    pages = 1

                    On Error Resume Next
                    Err.Clear
                    sh.DisplayPageBreaks = True

                    If Err.Number = 0 Then
                        pages = (sh.HPageBreaks.Count + 1) * _
                                (sh.VPageBreaks.Count + 1)
                    Else
                        pages = 1
                    End If

                    Err.Clear
                    On Error GoTo PageCountError

                    If pages < 1 Then pages = 1

                    total = total + pages

                End If

            Next sh

            wb.Close False
            excelApp.Quit

            Set wb = Nothing
            Set excelApp = Nothing

            GetPageCount = total

        Case "pdf"

            GetPageCount = GetPdfPageCount(filePath)

        Case Else

            GetPageCount = ""

    End Select

    Exit Function

PageCountError:

    Debug.Print "Ошибка подсчёта страниц: " & filePath & _
                " | " & Err.Description

    On Error Resume Next

    If Not wordDoc Is Nothing Then wordDoc.Close False
    If Not wordApp Is Nothing Then wordApp.Quit
    If Not wb Is Nothing Then wb.Close False
    If Not excelApp Is Nothing Then excelApp.Quit

    Set wordDoc = Nothing
    Set wordApp = Nothing
    Set wb = Nothing
    Set excelApp = Nothing

    GetPageCount = ""

End Function


Private Function WorksheetHasData(ByVal targetRange As Object) As Boolean

    On Error GoTo NoData

    WorksheetHasData = _
        (Application.WorksheetFunction.CountA(targetRange) > 0)

    Exit Function

NoData:

    WorksheetHasData = False

End Function


Private Function GetPdfPageCount(ByVal filePath As String) As Variant

    Dim stream As Object
    Dim bytes As Variant
    Dim textData As String
    Dim re As Object
    Dim matches As Object

    On Error GoTo PdfError

    Set stream = CreateObject("ADODB.Stream")

    stream.Type = 1
    stream.Open
    stream.LoadFromFile filePath

    bytes = stream.Read
    stream.Close

    textData = StrConv(bytes, vbUnicode)

    Set re = CreateObject("VBScript.RegExp")

    With re
        .Global = True
        .IgnoreCase = True
        .Pattern = "/Type\s*/Page(\s|/|>)"
    End With

    Set matches = re.Execute(textData)

    If matches.Count > 0 Then
        GetPdfPageCount = matches.Count
    Else
        GetPdfPageCount = ""
    End If

    Exit Function

PdfError:

    On Error Resume Next
    If Not stream Is Nothing Then stream.Close

    GetPdfPageCount = ""

End Function


' ============================================================
' ОФОРМЛЕНИЕ ТАБЛИЦЫ
' ============================================================

Private Sub FormatResultSheet( _
    ByVal ws As Worksheet, _
    ByVal lastRow As Long)

    Dim fullRange As Range
    Dim headerRange As Range

    Set headerRange = ws.Range("A1:J1")

    With ws.Cells
        .Font.Name = "Times New Roman"
        .Font.Size = 10
        .VerticalAlignment = xlVAlignCenter
    End With

    With headerRange
        .Font.Name = "Times New Roman"
        .Font.Bold = True
        .Font.Italic = True
        .Font.Color = RGB(31, 55, 37)
        .Interior.Color = RGB(198, 239, 206)
        .HorizontalAlignment = xlCenter
        .WrapText = True
    End With

    If lastRow >= 1 Then

        Set fullRange = ws.Range("A1:J" & lastRow)

        With fullRange.Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(160, 160, 160)
        End With

        fullRange.Font.Name = "Times New Roman"
        fullRange.VerticalAlignment = xlVAlignCenter

    End If

    ws.Columns("A").ColumnWidth = 8
    ws.Columns("B").ColumnWidth = 16
    ws.Columns("C").ColumnWidth = 12
    ws.Columns("D").ColumnWidth = 38
    ws.Columns("E").ColumnWidth = 22
    ws.Columns("F").ColumnWidth = 28
    ws.Columns("G").ColumnWidth = 18
    ws.Columns("H").ColumnWidth = 24
    ws.Columns("I").ColumnWidth = 14
    ws.Columns("J").ColumnWidth = 16

    ws.Rows(1).RowHeight = 32
    ws.Range("A1:J1").AutoFilter

    On Error Resume Next

    ws.Activate

    If Not ActiveWindow Is Nothing Then
        ActiveWindow.FreezePanes = False
        ActiveWindow.SplitRow = 1
        ActiveWindow.SplitColumn = 0
        ActiveWindow.FreezePanes = True
    End If

    On Error GoTo 0

End Sub
