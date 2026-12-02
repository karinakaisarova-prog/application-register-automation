Attribute VB_Name = "modWorkbookContext"
Option Explicit

' Книга с макросами, справочником data и перечнем — одна и та же книга.
' Запускатель работает в ThisWorkbook и не создаёт отдельную книгу результата.
Public gRegisterWorkbook As Workbook

Public Sub StartRegisterAutomation()
    Dim sourceWb As Workbook
    Dim sourceData As Worksheet
    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo Failed

    Set sourceWb = ThisWorkbook
    Set sourceData = TryGetWorksheet(sourceWb, "data")

    If sourceData Is Nothing Then
        MsgBox "В этой книге не найден лист с точным именем 'data'." & vbCrLf & _
               "Откройте подготовленную книгу, содержащую справочник data и макросы. " & _
               "Перечень будет создан в этой же книге.", _
               vbExclamation, "Нет справочника data"
        Exit Sub
    End If

    Set gRegisterWorkbook = sourceWb
    sourceWb.Activate

    MsgBox "Перечень будет создан в этой же книге, где находится лист data." & vbCrLf & _
           "Исходные документы останутся в выбранных папках; в Excel будут записаны ссылки на них.", _
           vbInformation, "Автоматизация перечня"

    CreateMultiFolderApplicationsListCorrected
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    On Error GoTo 0
    If failureNumber = 18 Then
        MsgBox "Операция отменена.", vbInformation, "Автоматизация перечня"
    Else
        MsgBox "Не удалось запустить формирование перечня." & vbCrLf & _
               "Ошибка " & failureNumber & ": " & failureDescription, _
               vbExclamation, "Автоматизация перечня"
    End If
End Sub

Public Function GetRegisterWorkbook() As Workbook
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim candidateWb As Workbook
    Dim candidateNames As String
    Dim candidateCount As Long
    Dim registerSheetFound As Boolean

    If Not gRegisterWorkbook Is Nothing Then
        Set ws = TryGetWorksheet(gRegisterWorkbook, "data")
        If Not ws Is Nothing Then
            Set GetRegisterWorkbook = gRegisterWorkbook
            Exit Function
        End If
        Set gRegisterWorkbook = Nothing
    End If

    Set ws = TryGetWorksheet(ThisWorkbook, "data")
    If Not ws Is Nothing Then
        Set gRegisterWorkbook = ThisWorkbook
        Set GetRegisterWorkbook = ThisWorkbook
        Exit Function
    End If

    If Not ActiveWorkbook Is Nothing Then
        Set ws = TryGetWorksheet(ActiveWorkbook, "data")
        If Not ws Is Nothing Then
            Set gRegisterWorkbook = ActiveWorkbook
            Set GetRegisterWorkbook = ActiveWorkbook
            Exit Function
        End If
    End If

    For Each wb In Application.Workbooks
        Set ws = TryGetWorksheet(wb, "data")
        If Not ws Is Nothing Then
            candidateCount = candidateCount + 1
            If Len(candidateNames) > 0 Then candidateNames = candidateNames & vbCrLf
            candidateNames = candidateNames & wb.FullName
            If candidateWb Is Nothing Then Set candidateWb = wb
        End If
    Next wb

    If candidateCount = 1 Then
        Set gRegisterWorkbook = candidateWb
        Set GetRegisterWorkbook = candidateWb
        Exit Function
    ElseIf candidateCount > 1 Then
        Err.Raise vbObjectError + 2102, "GetRegisterWorkbook", _
                  "Обнаружено несколько открытых книг с листом 'data':" & vbCrLf & candidateNames & vbCrLf & _
                  "Запустите макрос из подготовленной книги, чтобы однозначно определить место формирования перечня."
    End If

    candidateCount = 0
    candidateNames = ""
    Set candidateWb = Nothing

    If Not ActiveWorkbook Is Nothing Then
        For Each ws In ActiveWorkbook.Worksheets
            If IsRegisterSheet(ws) Then
                Set gRegisterWorkbook = ActiveWorkbook
                Set GetRegisterWorkbook = ActiveWorkbook
                Exit Function
            End If
        Next ws
    End If

    For Each wb In Application.Workbooks
        registerSheetFound = False
        For Each ws In wb.Worksheets
            If IsRegisterSheet(ws) Then
                registerSheetFound = True
                Exit For
            End If
        Next ws

        If registerSheetFound Then
            candidateCount = candidateCount + 1
            If Len(candidateNames) > 0 Then candidateNames = candidateNames & vbCrLf
            candidateNames = candidateNames & wb.FullName
            If candidateWb Is Nothing Then Set candidateWb = wb
        End If
    Next wb

    If candidateCount = 1 Then
        Set gRegisterWorkbook = candidateWb
        Set GetRegisterWorkbook = candidateWb
        Exit Function
    ElseIf candidateCount > 1 Then
        Err.Raise vbObjectError + 2103, "GetRegisterWorkbook", _
                  "Обнаружено несколько открытых книг с существующими перечнями приложений:" & vbCrLf & candidateNames & vbCrLf & _
                  "Запустите макрос из нужной книги или закройте остальные книги с перечнями."
    End If

    Err.Raise vbObjectError + 2101, "GetRegisterWorkbook", _
              "Не удалось определить книгу для перечня. Откройте книгу с листом 'data' или с существующим перечнем приложений."
End Function

Private Function TryGetWorksheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim lookupError As Long

    If wb Is Nothing Then Exit Function

    On Error Resume Next
    Err.Clear
    Set TryGetWorksheet = wb.Worksheets(sheetName)
    lookupError = Err.Number
    On Error GoTo 0

    If lookupError = 18 Then Err.Raise 18
End Function

Public Function GetActiveRegisterSheet() As Worksheet
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim candidateWs As Worksheet
    Dim registerSheetCount As Long
    Dim registerNames As String

    Set wb = GetRegisterWorkbook()
    If wb Is Nothing Then Exit Function

    If Not ActiveWorkbook Is Nothing Then
        If ActiveWorkbook Is wb Then
            If TypeName(ActiveSheet) = "Worksheet" Then
                If IsRegisterSheet(ActiveSheet) Then
                    Set GetActiveRegisterSheet = ActiveSheet
                    Exit Function
                End If
            End If
        End If
    End If

    For Each ws In wb.Worksheets
        If IsRegisterSheet(ws) Then
            registerSheetCount = registerSheetCount + 1
            If Len(registerNames) > 0 Then registerNames = registerNames & vbCrLf
            registerNames = registerNames & "— " & ws.Name
            If candidateWs Is Nothing Then Set candidateWs = ws
        End If
    Next ws

    If registerSheetCount = 1 Then
        Set GetActiveRegisterSheet = candidateWs
    ElseIf registerSheetCount > 1 Then
        Err.Raise vbObjectError + 2104, "GetActiveRegisterSheet", _
                  "В книге «" & wb.Name & "» найдено несколько листов перечня:" & vbCrLf & registerNames & vbCrLf & _
                  "Активируйте нужный лист перечня и повторите запуск."
    End If
End Function

' Лист перечня - по заголовкам строки 2. Читается .Text, а не .Value:
' ячейка с ошибкой формулы (#Н/Д) не должна обрывать поиск.
Public Function IsRegisterSheet(ByVal ws As Worksheet) As Boolean
    If ws Is Nothing Then Exit Function
    IsRegisterSheet = (Trim$(CStr(ws.Cells(2, 1).Text)) = "№ п/п" And _
                       Trim$(CStr(ws.Cells(2, 6).Text)) = "Ответственное лицо" And _
                       Trim$(CStr(ws.Cells(2, 8).Text)) = "Раздел")
End Function

' Полный путь из адреса гиперссылки. После сохранения книги Excel хранит
' ссылки относительно её папки («Папка\файл.pdf», «..\Документы\файл.pdf»),
' а макросам нужен полный путь.
Public Function ResolveLinkPath(ByVal addr As String, ByVal wb As Workbook) As String
    Dim fso As Object
    Dim basePath As String
    Dim workbookPath As String
    Dim operationError As Long
    Dim baseIsAbsolute As Boolean

    addr = Trim$(addr)
    ResolveLinkPath = addr
    If Len(addr) = 0 Then Exit Function
    If addr Like "[A-Za-z]:*" Then Exit Function
    If Left$(addr, 2) = "\\" Then Exit Function
    If Left$(addr, 2) = "//" Then Exit Function
    If InStr(1, addr, "://", vbTextCompare) > 0 Then Exit Function
    If LCase$(Left$(addr, 5)) = "file:" Then Exit Function

    On Error Resume Next
    Err.Clear
    basePath = CStr(wb.BuiltinDocumentProperties("Hyperlink base").Value)
    operationError = Err.Number
    If operationError = 18 Then
        On Error GoTo 0
        Err.Raise 18
    End If
    If operationError <> 0 Then
        Err.Clear
        basePath = ""
    End If

    If Len(basePath) = 0 Then
        Err.Clear
        basePath = wb.Path
        operationError = Err.Number
        If operationError = 18 Then
            On Error GoTo 0
            Err.Raise 18
        End If
        If operationError <> 0 Then
            Err.Clear
            On Error GoTo 0
            Exit Function
        End If
    End If

    If Len(basePath) = 0 Or InStr(1, basePath, "://", vbTextCompare) > 0 Then
        On Error GoTo 0
        Exit Function
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    operationError = Err.Number
    If operationError = 18 Then
        On Error GoTo 0
        Err.Raise 18
    End If
    If operationError <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If

    basePath = Replace(basePath, "/", "\")
    baseIsAbsolute = False
    If Len(basePath) >= 3 Then
        baseIsAbsolute = (Mid$(basePath, 2, 1) = ":" And Mid$(basePath, 3, 1) = "\")
    End If
    If Left$(basePath, 2) = "\\" Then baseIsAbsolute = True

    If Not baseIsAbsolute Then
        If (Len(basePath) >= 2 And Mid$(basePath, 2, 1) = ":") Or Left$(basePath, 1) = "\" Then
            On Error GoTo 0
            Exit Function
        End If

        Err.Clear
        workbookPath = CStr(wb.Path)
        operationError = Err.Number
        If operationError = 18 Then
            On Error GoTo 0
            Err.Raise 18
        End If
        If operationError <> 0 Then
            Err.Clear
            On Error GoTo 0
            Exit Function
        End If

        workbookPath = Replace(workbookPath, "/", "\")
        If Not ((Len(workbookPath) >= 3 And Mid$(workbookPath, 2, 1) = ":" And Mid$(workbookPath, 3, 1) = "\") Or _
                Left$(workbookPath, 2) = "\\") Then
            On Error GoTo 0
            Exit Function
        End If

        Err.Clear
        basePath = fso.GetAbsolutePathName(fso.BuildPath(workbookPath, basePath))
        operationError = Err.Number
        If operationError = 18 Then
            On Error GoTo 0
            Err.Raise 18
        End If
        If operationError <> 0 Then
            Err.Clear
            On Error GoTo 0
            Exit Function
        End If
    End If

    Err.Clear
    ResolveLinkPath = fso.GetAbsolutePathName(fso.BuildPath(basePath, Replace(addr, "/", "\")))
    operationError = Err.Number
    If operationError = 18 Then
        On Error GoTo 0
        Err.Raise 18
    End If
    If operationError <> 0 Then
        Err.Clear
        ResolveLinkPath = addr
    End If
    On Error GoTo 0
End Function
