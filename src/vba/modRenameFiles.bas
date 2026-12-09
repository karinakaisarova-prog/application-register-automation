Attribute VB_Name = "modRenameFiles"
Option Explicit

' Безопасное переименование файлов по данным существующего перечня.
' Столбцы: B — объект, C — номер приложения, D — наименование, G — ссылка на файл.
' Перед переименованием показывает предварительный список и запрашивает подтверждение; существующие файлы не перезаписываются.

Private Const FIRST_DATA_ROW As Long = 3
Private Const COL_OBJECT As Long = 2
Private Const COL_APP_NUMBER As Long = 3
Private Const COL_TITLE As Long = 4
Private Const COL_LINK As Long = 7
Private Const LOG_SHEET As String = "Журнал переименования"
Private Const SKIP_SHEET As String = "Пропуски переименования"
Private Const PREVIEW_MAX_LEN As Long = 700   ' окно MsgBox показывает около 1024 символов

Public Sub RenameFilesFromRegister()
    Dim ws As Worksheet, logWs As Worksheet
    Dim lastRow As Long, r As Long, logRow As Long, firstLogRow As Long
    Dim oldPath As String, newPath As String, newName As String, ext As String
    Dim objectName As String, appNo As String, titleText As String
    Dim plan As Collection, rec As Object, seen As Object, seenSource As Object, item As Variant
    Dim preview As String, problems As String, failure As String, batchId As String
    Dim renamed As Long, failed As Long
    Dim oldScreen As Boolean, oldEvents As Boolean, oldAlerts As Boolean
    Dim oldStatusBar As Variant
    Dim oldCancelKey As XlEnableCancelKey
    Dim renamedItems As Collection
    Dim rollbackItem As Variant
    Dim rollbackIndex As Long
    Dim rollbackError As String
    Dim renameInProgress As Boolean
    Dim currentRenameItem As Object
    Dim alreadyTracked As Boolean
    Dim shownCount As Long

    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    oldAlerts = Application.DisplayAlerts
    oldStatusBar = Application.StatusBar
    oldCancelKey = Application.EnableCancelKey
    Set renamedItems = New Collection
    On Error GoTo Failed
    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set gRegisterWorkbook = Nothing
    Set ws = GetActiveRegisterSheet()
    If ws Is Nothing Then
        MsgBox "Не найден лист перечня в книге результата. Сначала сформируйте перечень.", vbExclamation
        GoTo CleanExit
    End If
    lastRow = ws.Cells(ws.Rows.Count, COL_LINK).End(xlUp).Row
    If lastRow < FIRST_DATA_ROW Then
        MsgBox "На активном листе нет строк для переименования.", vbInformation
        GoTo CleanExit
    End If

    Set plan = New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    Set seenSource = CreateObject("Scripting.Dictionary")
    seenSource.CompareMode = vbTextCompare

    For r = FIRST_DATA_ROW To lastRow
        DoEvents
        oldPath = RegisterFilePath(ws.Cells(r, COL_LINK))
        If Len(oldPath) = 0 Then
            If ws.Cells(r, COL_LINK).Hyperlinks.Count > 0 Or Len(Trim$(CStr(ws.Cells(r, COL_LINK).Text))) > 0 Then
                problems = problems & "Строка " & r & ": ссылка на файл не распознана (адрес интернета или неполный путь)." & vbCrLf
            End If
            GoTo ContinueRow
        End If
        If Not PathExists(oldPath) Then
            problems = problems & "Строка " & r & ": исходный файл не найден — " & oldPath & vbCrLf
            GoTo ContinueRow
        End If
        If seenSource.Exists(oldPath) Then
            problems = problems & "Строка " & r & ": этот исходный файл уже указан в строке " & _
                       seenSource(oldPath) & "; повторная обработка пропущена." & vbCrLf
            GoTo ContinueRow
        End If

        objectName = Trim$(CStr(ws.Cells(r, COL_OBJECT).Value))
        appNo = Trim$(CStr(ws.Cells(r, COL_APP_NUMBER).Value))
        titleText = Trim$(CStr(ws.Cells(r, COL_TITLE).Value))
        If Len(objectName) = 0 Or Len(appNo) = 0 Or Len(titleText) = 0 Then
            problems = problems & "Строка " & r & ": заполните Объект, № Прил. и Наименование." & vbCrLf
            GoTo ContinueRow
        End If

        ext = FileExtensionFromPath(oldPath)
        newName = CleanFileName(objectName & "_Приложение № " & appNo & "_" & titleText) & ext
        newPath = Left$(oldPath, InStrRev(oldPath, Application.PathSeparator)) & newName

        ' Для каждого исходного файла используется первая строка с полными данными для имени,
        ' даже если имя уже правильное или целевой файл занят. Следующие строки
        ' не должны повторно переименовывать тот же файл по другим данным перечня.
        seenSource(oldPath) = r
        If StrComp(oldPath, newPath, vbTextCompare) = 0 Then
            problems = problems & "Строка " & r & ": имя файла уже соответствует полям перечня; переименование не требуется." & vbCrLf
            GoTo ContinueRow
        End If
        If seen.Exists(newPath) Then
            problems = problems & "Строка " & r & ": дублируется целевое имя — " & newName & vbCrLf
            GoTo ContinueRow
        End If
        seen(newPath) = True
        If PathExists(newPath) Then
            problems = problems & "Строка " & r & ": целевой файл уже существует — " & newPath & vbCrLf
            GoTo ContinueRow
        End If

        Set rec = CreateObject("Scripting.Dictionary")
        rec("Row") = r
        rec("OldPath") = oldPath
        rec("NewPath") = newPath
        rec("OldName") = Mid$(oldPath, InStrRev(oldPath, Application.PathSeparator) + 1)
        rec("NewName") = newName
        plan.Add rec
ContinueRow:
    Next r

    If plan.Count = 0 Then
        WriteRenamePlanSheet ws, plan, problems
        MsgBox "Нет безопасных переименований для выполнения." & _
               IIf(Len(problems) > 0, vbCrLf & "Пропущено строк: " & CountLines(problems) & _
                   vbCrLf & "Причины - на листе «" & SKIP_SHEET & "».", ""), vbInformation
        GoTo CleanExit
    End If

    ' Окно MsgBox обрезает текст после ~1024 символов: показываем начало списка,
    ' полный план и пропуски - на листе «Пропуски переименования».
    WriteRenamePlanSheet ws, plan, problems
    preview = "Лист перечня: " & ws.Name & vbCrLf & _
              "Будут переименованы файлы: " & plan.Count & vbCrLf & vbCrLf
    shownCount = 0
    For Each item In plan
        If Len(preview) > PREVIEW_MAX_LEN Then Exit For
        preview = preview & CStr(item("OldName")) & vbCrLf & "  -> " & CStr(item("NewName")) & vbCrLf
        shownCount = shownCount + 1
    Next item
    If shownCount < plan.Count Then preview = preview & "... и ещё " & (plan.Count - shownCount) & vbCrLf
    If Len(problems) > 0 Then preview = preview & vbCrLf & "Пропущено строк: " & CountLines(problems)
    preview = preview & vbCrLf & "Полный список - на листе «" & SKIP_SHEET & "»."
    If MsgBox(preview & vbCrLf & vbCrLf & "Продолжить? Исходные файлы будут переименованы.", _
              vbYesNo + vbQuestion + vbDefaultButton2, "Подтверждение переименования") <> vbYes Then GoTo CleanExit

    Set logWs = GetOrCreateRenameLog(LOG_SHEET)
    If Len(CStr(logWs.Cells(1, 1).Value)) = 0 Then
        logWs.Range("A1:G1").Value = Array("Дата", "Лист перечня", "Строка перечня", "Старый путь", "Новое имя", "Новый путь", "Статус/ошибка")
    End If
    If Len(CStr(logWs.Cells(1, 8).Value)) = 0 Then logWs.Cells(1, 8).Value = "ID пакета"
    firstLogRow = logWs.Cells(logWs.Rows.Count, 1).End(xlUp).Row + 1
    logRow = firstLogRow
    batchId = Format$(Now, "yyyymmdd_hhnnss") & "_" & Format$(logRow, "000000")

    For Each item In plan
        logWs.Cells(logRow, 1).Value = Now
        logWs.Cells(logRow, 2).Value = ws.Name
        logWs.Cells(logRow, 3).Value = item("Row")
        logWs.Cells(logRow, 4).Value = item("OldPath")
        logWs.Cells(logRow, 5).Value = item("NewName")
        logWs.Cells(logRow, 6).Value = item("NewPath")
        logWs.Cells(logRow, 7).Value = "Подготовка"
        logWs.Cells(logRow, 8).Value = batchId
        logRow = logRow + 1
    Next item

    logWs.Parent.Save
    logRow = firstLogRow

    For Each item In plan
        DoEvents
        Set currentRenameItem = item
        renameInProgress = True
        failure = TryRenameFile(CStr(item("OldPath")), CStr(item("NewPath")))
        If Len(failure) = 0 Then
            renamedItems.Add item
            renameInProgress = False
            logWs.Cells(logRow, 7).Value = "Файл переименован; обновление ссылки"
            On Error Resume Next
            Err.Clear
            ws.Cells(CLng(item("Row")), COL_LINK).Hyperlinks.Delete
            If Err.Number = 0 Then
                ws.Hyperlinks.Add Anchor:=ws.Cells(CLng(item("Row")), COL_LINK), _
                    Address:=CStr(item("NewPath")), TextToDisplay:="Открыть файл"
            End If
            If Err.Number <> 0 Then
                failure = "Не удалось обновить гиперссылку в строке " & item("Row") & ": " & Err.Description
                If Err.Number = 18 Then
                    Err.Clear
                    On Error GoTo Failed
                    Err.Raise 18, "RenameFilesFromRegister", failure
                End If
                Err.Clear
                On Error GoTo Failed
                Err.Raise vbObjectError + 2401, "RenameFilesFromRegister", failure
            End If
            On Error GoTo Failed
            logWs.Cells(logRow, 7).Value = "Переименован"
            renamed = renamed + 1
        Else
            renameInProgress = False
            logWs.Cells(logRow, 7).Value = "Ошибка: " & failure
            failed = failed + 1
        End If
        logWs.Parent.Save
        logRow = logRow + 1
        Application.StatusBar = "Переименование: " & (renamed + failed) & " из " & plan.Count
    Next item

    FormatRenameLog logWs
    MsgBox "Переименование завершено. Успешно: " & renamed & "; ошибок: " & failed & _
           IIf(Len(problems) > 0, vbCrLf & "Пропущено строк: " & CountLines(problems) & _
               " - причины на листе «" & SKIP_SHEET & "».", "") & vbCrLf & _
           "Подробности - в журнале «" & LOG_SHEET & "».", vbInformation
    GoTo CleanExit

Failed:
    failure = Err.Description
    If Err.Number = 18 Then failure = "Операция отменена пользователем (Ctrl+Break)."
    ' Если пакетная операция была прервана, отменяет все переименования, выполненные в этом запуске.
    ' На время восстановления отключает повторное прерывание, иначе второй останов
    ' может помешать завершить откат.
    On Error Resume Next
    Application.EnableCancelKey = xlDisabled
    If renameInProgress And Not currentRenameItem Is Nothing Then
        If PathExists(CStr(currentRenameItem("NewPath"))) And _
           Not PathExists(CStr(currentRenameItem("OldPath"))) Then
            alreadyTracked = False
            For rollbackIndex = 1 To renamedItems.Count
                Set rollbackItem = renamedItems(rollbackIndex)
                If CLng(rollbackItem("Row")) = CLng(currentRenameItem("Row")) Then
                    alreadyTracked = True
                    Exit For
                End If
            Next rollbackIndex
            If Not alreadyTracked Then renamedItems.Add currentRenameItem
        End If
    End If
    If Not renamedItems Is Nothing Then
        ' Отменяет изменения в обратном порядке.
        For rollbackIndex = renamedItems.Count To 1 Step -1
            Set rollbackItem = renamedItems(rollbackIndex)
            rollbackError = TryRenameFile(CStr(rollbackItem("NewPath")), CStr(rollbackItem("OldPath")))
            If Len(rollbackError) = 0 Then
                rollbackError = ""
                If Not ws Is Nothing Then
                    rollbackError = RestoreRegisterHyperlinkChecked(ws, CLng(rollbackItem("Row")), _
                                        CStr(rollbackItem("NewPath")), CStr(rollbackItem("OldPath")))
                End If
                If Len(rollbackError) > 0 Then
                    problems = problems & "Файл возвращён, но ссылка в строке " & CLng(rollbackItem("Row")) & _
                               " не восстановлена: " & rollbackError & vbCrLf
                End If
                ' Журнал фиксирует и восстановление файлов, и возможные проблемы с исправлением ссылок.
                If Not logWs Is Nothing And Len(batchId) > 0 Then
                    For r = 2 To logWs.Cells(logWs.Rows.Count, 1).End(xlUp).Row
                        If Trim$(CStr(logWs.Cells(r, 8).Value)) = batchId And _
                           StrComp(CStr(logWs.Cells(r, 4).Value), CStr(rollbackItem("OldPath")), vbTextCompare) = 0 Then
                            If Len(rollbackError) = 0 Then
                                logWs.Cells(r, 7).Value = "Автоматически отменён после прерывания"
                            Else
                                logWs.Cells(r, 7).Value = "Файл возвращён; ошибка восстановления ссылки: " & rollbackError
                            End If
                            Exit For
                        End If
                    Next r
                End If
            Else
                problems = problems & "Не удалось автоматически отменить: " & CStr(rollbackItem("NewPath")) & _
                           " (" & rollbackError & ")" & vbCrLf
                If Not logWs Is Nothing And Len(batchId) > 0 Then
                    For r = 2 To logWs.Cells(logWs.Rows.Count, 1).End(xlUp).Row
                        If Trim$(CStr(logWs.Cells(r, 8).Value)) = batchId And _
                           StrComp(CStr(logWs.Cells(r, 4).Value), CStr(rollbackItem("OldPath")), vbTextCompare) = 0 Then
                            logWs.Cells(r, 7).Value = "Ошибка автоматического отката: " & rollbackError
                            Exit For
                        End If
                    Next r
                End If
            End If
        Next rollbackIndex
    End If
    If Not logWs Is Nothing Then logWs.Parent.Save
    On Error GoTo 0
    MsgBox Left$(failure, 300) & vbCrLf & _
           IIf(Len(problems) > 0, "Проблем и пропусков: " & CountLines(problems) & vbCrLf, "") & _
           "Выполненные в этом запуске переименования автоматически отменены, где это удалось. " & _
           "Проверьте журнал «" & LOG_SHEET & "» и пути файлов.", vbExclamation
CleanExit:
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    Application.DisplayAlerts = oldAlerts
    Application.StatusBar = oldStatusBar
    Application.EnableCancelKey = oldCancelKey
End Sub

Public Sub RollbackLastRenameBatch()
    Dim logWs As Worksheet, registerWs As Worksheet
    Dim lastRow As Long, r As Long, registerRow As Long, logRow As Long
    Dim oldPath As String, newPath As String, statusText As String
    Dim restored As Long, skipped As Long, errText As String, sheetName As String, batchId As String
    Dim oldScreen As Boolean, oldEvents As Boolean, oldAlerts As Boolean
    Dim oldStatusBar As Variant, oldCancelKey As XlEnableCancelKey
    Dim reversedItems As Collection, item As Object, doneItem As Object
    Dim failure As String, recoveryError As String, itemPath As Variant
    Dim candidateOldPath As String, candidateNewPath As String
    Dim recoveryIndex As Long
    Dim rollbackInProgress As Boolean
    Dim activeRollbackItem As Object
    Dim alreadyTracked As Boolean
    Dim linkProblems As Long

    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    oldAlerts = Application.DisplayAlerts
    oldStatusBar = Application.StatusBar
    oldCancelKey = Application.EnableCancelKey
    Set reversedItems = New Collection
    On Error GoTo Failed
    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set gRegisterWorkbook = Nothing
    If GetRegisterWorkbook() Is Nothing Then
        MsgBox "Не найдена книга результата. Сначала запустите автоматизацию и сформируйте перечень.", _
               vbExclamation, "Откат переименования"
        GoTo CleanExit
    End If

    On Error Resume Next
    Set logWs = GetRegisterWorkbook().Worksheets(LOG_SHEET)
    On Error GoTo Failed
    If logWs Is Nothing Then
        MsgBox "Журнал переименования не найден. Пока нет операций, которые можно откатить.", _
               vbInformation, "Откат переименования"
        GoTo CleanExit
    End If
    lastRow = logWs.Cells(logWs.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "Журнал переименования пуст.", vbInformation
        GoTo CleanExit
    End If

    batchId = ""
    ' Определяет последнюю операцию по фактическим путям файлов, а не только по состоянию журнала.
    ' Это позволяет повторить незавершённый откат после предыдущей ошибки.
    For r = lastRow To 2 Step -1
        candidateOldPath = CStr(logWs.Cells(r, 4).Value)
        candidateNewPath = CStr(logWs.Cells(r, 6).Value)
        statusText = CStr(logWs.Cells(r, 7).Value)
        If Len(Trim$(CStr(logWs.Cells(r, 8).Value))) > 0 And _
           Len(candidateOldPath) > 0 And Len(candidateNewPath) > 0 Then
            If PathExists(candidateNewPath) And Not PathExists(candidateOldPath) Then
                batchId = Trim$(CStr(logWs.Cells(r, 8).Value))
                Exit For
            ElseIf PathExists(candidateOldPath) And Not PathExists(candidateNewPath) Then
                If Left$(statusText, Len("Файл возвращён; ошибка восстановления ссылки:")) = "Файл возвращён; ошибка восстановления ссылки:" Or _
                   Left$(statusText, Len("Ошибка восстановления после прерывания:")) = "Ошибка восстановления после прерывания:" Or _
                   statusText = "Ошибка отката" Or _
                   Left$(statusText, Len("Ошибка отката:")) = "Ошибка отката:" Or _
                   statusText = "Откат пропущен" Or _
                   Left$(statusText, Len("Откат пропущен:")) = "Откат пропущен:" Then
                    batchId = Trim$(CStr(logWs.Cells(r, 8).Value))
                    Exit For
                End If
            End If
        End If
    Next r
    If Len(batchId) = 0 Then
        MsgBox "В журнале нет переименованных файлов, доступных для отката. Старые записи без ID пакета автоматически не откатываются.", vbExclamation
        GoTo CleanExit
    End If
    If MsgBox("Отменить последнее переименование (пакет " & batchId & ")? " & _
              "Если исходное имя уже занято, файл будет пропущен. При прерывании макрос попытается вернуть уже откатанные файлы к новым именам.", _
              vbYesNo + vbQuestion + vbDefaultButton2, "Откат переименования") <> vbYes Then GoTo CleanExit

    For r = lastRow To 2 Step -1
        DoEvents
        Application.StatusBar = "Откат переименования: запись " & r & " из " & lastRow
        statusText = CStr(logWs.Cells(r, 7).Value)
        If Trim$(CStr(logWs.Cells(r, 8).Value)) = batchId Then
            oldPath = CStr(logWs.Cells(r, 4).Value)
            newPath = CStr(logWs.Cells(r, 6).Value)
            If Left$(statusText, Len("Ошибка:")) = "Ошибка:" Then
                logWs.Cells(r, 7).Value = "Не требует отката: исходное переименование не выполнено"
                skipped = skipped + 1
            ElseIf PathExists(oldPath) And Not PathExists(newPath) Then
                If statusText = "Подготовка" Then
                    logWs.Cells(r, 7).Value = "Не требует отката: переименование не начиналось"
                    skipped = skipped + 1
                Else
                    ' Не считает файл откатанным только по расположению: проверяет, что журнал подтверждает исходное переименование.
                    If statusText = "Файл переименован; обновление ссылки" Or _
                   statusText = "Переименован" Or _
                   Left$(statusText, Len("Файл возвращён; ошибка восстановления ссылки:")) = "Файл возвращён; ошибка восстановления ссылки:" Or _
                   statusText = "Откатан" Or _
                   statusText = "Автоматически отменён после прерывания" Or _
                   Left$(statusText, Len("Ошибка автоматического отката:")) = "Ошибка автоматического отката:" Or _
                   Left$(statusText, Len("Ошибка восстановления после прерывания:")) = "Ошибка восстановления после прерывания:" Or _
                   statusText = "Ошибка отката" Or _
                   Left$(statusText, Len("Ошибка отката:")) = "Ошибка отката:" Or _
                   statusText = "Откат пропущен" Or _
                   Left$(statusText, Len("Откат пропущен:")) = "Откат пропущен:" Then
                    sheetName = CStr(logWs.Cells(r, 2).Value)
                    registerRow = CLng(Val(logWs.Cells(r, 3).Value))
                    Set registerWs = Nothing
                    On Error Resume Next
                    Set registerWs = GetRegisterWorkbook().Worksheets(sheetName)
                    On Error GoTo Failed
                    recoveryError = ""
                    If Not registerWs Is Nothing And registerRow > 0 Then
                        recoveryError = RestoreRegisterHyperlinkChecked(registerWs, registerRow, newPath, oldPath)
                    Else
                        recoveryError = "Не найден лист или строка перечня для обновления ссылки."
                    End If
                    If Len(recoveryError) = 0 Then
                        logWs.Cells(r, 7).Value = "Откатан"
                        restored = restored + 1
                    Else
                        logWs.Cells(r, 7).Value = "Файл возвращён; ошибка восстановления ссылки: " & recoveryError
                        skipped = skipped + 1
                    End If
                Else
                    logWs.Cells(r, 7).Value = "Не требует отката: успешное переименование не подтверждено журналом"
                    skipped = skipped + 1
                    End If
                End If
            ElseIf Not PathExists(newPath) Or PathExists(oldPath) Then
                logWs.Cells(r, 7).Value = "Откат пропущен: конфликт путей (проверьте оба имени)"
                skipped = skipped + 1
            Else
                Set activeRollbackItem = CreateObject("Scripting.Dictionary")
                activeRollbackItem("LogRow") = r
                activeRollbackItem("OldPath") = oldPath
                activeRollbackItem("NewPath") = newPath
                activeRollbackItem("SheetName") = CStr(logWs.Cells(r, 2).Value)
                activeRollbackItem("RegisterRow") = CLng(Val(logWs.Cells(r, 3).Value))
                rollbackInProgress = True
                errText = TryRenameFile(newPath, oldPath)
                If Len(errText) = 0 Then
                    ' Фиксирует изменение сразу после операции с файлом, чтобы восстановление после прерывания могло его обнаружить.
                    Set doneItem = activeRollbackItem
                    reversedItems.Add doneItem
                    rollbackInProgress = False

                    logWs.Cells(r, 7).Value = "Откатан"
                    sheetName = CStr(doneItem("SheetName"))
                    registerRow = CLng(doneItem("RegisterRow"))
                    Set registerWs = Nothing
                    On Error Resume Next
                    Set registerWs = GetRegisterWorkbook().Worksheets(sheetName)
                    On Error GoTo Failed
                    recoveryError = ""
                    If Not registerWs Is Nothing And registerRow > 0 Then
                        recoveryError = RestoreRegisterHyperlinkChecked(registerWs, registerRow, newPath, oldPath)
                    Else
                        recoveryError = "Не найден лист или строка перечня для обновления ссылки."
                    End If
                    If Len(recoveryError) = 0 Then
                        logWs.Cells(r, 7).Value = "Откатан"
                    Else
                        ' файл возвращён - считается восстановленным; ссылка отмечена в журнале
                        logWs.Cells(r, 7).Value = "Файл возвращён; ошибка восстановления ссылки: " & recoveryError
                        linkProblems = linkProblems + 1
                    End If
                    restored = restored + 1
                Else
                    rollbackInProgress = False
                    logWs.Cells(r, 7).Value = "Ошибка отката: " & errText
                    skipped = skipped + 1
                End If
            End If
        End If
    Next r
    FormatRenameLog logWs
    ' Журнал и ссылки должны совпадать с файлами на диске, даже если Excel
    ' закроют без сохранения.
    logWs.Parent.Save
    MsgBox "Откат завершён. Восстановлено: " & restored & "; пропущено: " & skipped & _
           IIf(linkProblems > 0, vbCrLf & "Ссылок не обновлено: " & linkProblems & " (см. журнал)", ""), vbInformation
    GoTo CleanExit

Failed:
    failure = Err.Description
    If Err.Number = 18 Then failure = "Операция отменена пользователем (Ctrl+Break)."
    ' Пытается вернуть файлы, уже переименованные в этом запуске, к состоянию после переименования.
    On Error Resume Next
    Application.EnableCancelKey = xlDisabled
    If rollbackInProgress And Not activeRollbackItem Is Nothing Then
        If PathExists(CStr(activeRollbackItem("OldPath"))) And _
           Not PathExists(CStr(activeRollbackItem("NewPath"))) Then
            alreadyTracked = False
            For recoveryIndex = 1 To reversedItems.Count
                Set item = reversedItems(recoveryIndex)
                If CLng(item("LogRow")) = CLng(activeRollbackItem("LogRow")) Then
                    alreadyTracked = True
                    Exit For
                End If
            Next recoveryIndex
            If Not alreadyTracked Then reversedItems.Add activeRollbackItem
        End If
    End If
    ' Отменяет действия отката в обратном порядке, чтобы вернуть состояние до начала отката.
    For recoveryIndex = reversedItems.Count To 1 Step -1
        Set item = reversedItems(recoveryIndex)
        recoveryError = TryRenameFile(CStr(item("OldPath")), CStr(item("NewPath")))
        logRow = CLng(item("LogRow"))
        If Len(recoveryError) = 0 Then
            logWs.Cells(logRow, 7).Value = "Переименован"
            Set registerWs = Nothing
            Set registerWs = GetRegisterWorkbook().Worksheets(CStr(item("SheetName")))
            recoveryError = ""
            If Not registerWs Is Nothing And CLng(item("RegisterRow")) > 0 Then
                recoveryError = RestoreRegisterHyperlinkChecked(registerWs, CLng(item("RegisterRow")), _
                                    CStr(item("OldPath")), CStr(item("NewPath")))
            Else
                recoveryError = "Не найден лист или строка перечня для обновления ссылки."
            End If
            If Len(recoveryError) > 0 Then
                logWs.Cells(logRow, 7).Value = "Файл возвращён к новому имени; ошибка восстановления ссылки: " & recoveryError
                failure = failure & vbCrLf & "Файл восстановлен, но ссылка не обновлена: " & CStr(item("NewPath")) & _
                          " (" & recoveryError & ")"
            End If
        Else
            logWs.Cells(logRow, 7).Value = "Ошибка восстановления после прерывания: " & recoveryError
            failure = failure & vbCrLf & "Не удалось вернуть файл к новому имени: " & CStr(item("OldPath")) & _
                      " (" & recoveryError & ")"
        End If
    Next recoveryIndex
    If Not logWs Is Nothing Then logWs.Parent.Save
    On Error GoTo 0
    MsgBox "Откат прерван. Макрос попытался вернуть уже обработанные файлы к состоянию до отката." & vbCrLf & _
           failure & vbCrLf & "Проверьте журнал переименования и фактические имена файлов.", vbExclamation
    GoTo CleanExit

CleanExit:
    On Error Resume Next
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    Application.DisplayAlerts = oldAlerts
    Application.StatusBar = oldStatusBar
    Application.EnableCancelKey = oldCancelKey
    On Error GoTo 0
End Sub


Private Function RestoreRegisterHyperlink(ByVal targetWs As Worksheet, ByVal rowNo As Long, ByVal filePath As String) As String
    Dim savedErrNumber As Long
    Dim savedErrDescription As String
    On Error GoTo LinkError
    targetWs.Cells(rowNo, COL_LINK).Hyperlinks.Delete
    targetWs.Hyperlinks.Add Anchor:=targetWs.Cells(rowNo, COL_LINK), _
        Address:=filePath, TextToDisplay:="Открыть файл"
    Exit Function
LinkError:
    savedErrNumber = Err.Number
    savedErrDescription = Err.Description
    If savedErrNumber = 18 Then
        On Error GoTo 0
        Err.Raise savedErrNumber, "RestoreRegisterHyperlink", savedErrDescription
    End If
    RestoreRegisterHyperlink = savedErrDescription
    Err.Clear
End Function

Private Function TryRenameFile(ByVal oldPath As String, ByVal newPath As String) As String
    Dim savedErrNumber As Long
    Dim fso As Object
    Dim savedErrDescription As String
    On Error GoTo RenameError
    If Not PathExists(oldPath) Then
        TryRenameFile = "Исходный файл не найден."
        Exit Function
    End If
    If PathExists(newPath) Then
        TryRenameFile = "Целевой файл уже существует."
        Exit Function
    End If
    ' FileSystemObject понимает любые буквы в именах (оператор Name - только кодировку Windows)
    Set fso = CreateObject("Scripting.FileSystemObject")
    fso.MoveFile oldPath, newPath
    ' Переименование считается успешным, только если файл действительно появился под новым именем
    If Not PathExists(newPath) Then
        If PathExists(oldPath) Then
            TryRenameFile = "Файл не переименован: он остался под прежним именем."
        Else
            TryRenameFile = "После переименования файл не найден ни по новому, ни по старому пути - проверьте вручную: " & oldPath & " -> " & newPath
        End If
    End If
    Exit Function
RenameError:
    savedErrNumber = Err.Number
    savedErrDescription = Err.Description
    If savedErrNumber = 18 Then
        On Error GoTo 0
        Err.Raise savedErrNumber, "TryRenameFile", savedErrDescription
    End If
    TryRenameFile = savedErrDescription
    Err.Clear
End Function

Private Function RegisterFilePath(ByVal c As Range) As String
    Dim linkAddress As String
    Dim savedErrNumber As Long
    Dim savedErrDescription As String
    On Error Resume Next
    Err.Clear
    If c.Hyperlinks.Count > 0 Then
        linkAddress = Trim$(CStr(c.Hyperlinks(1).Address))
        If Err.Number = 18 Then
            savedErrNumber = Err.Number
            savedErrDescription = Err.Description
            On Error GoTo 0
            Err.Raise savedErrNumber, "RegisterFilePath", savedErrDescription
        End If
        If Len(linkAddress) = 0 Then Exit Function
        RegisterFilePath = ResolveLinkPath(linkAddress, c.Worksheet.Parent)
    Else
        RegisterFilePath = Trim$(CStr(c.Value))
    End If
    On Error GoTo 0
    RegisterFilePath = NormalizeRegisterPath(RegisterFilePath)
End Function

Private Function NormalizeRegisterPath(ByVal value As String) As String
    Dim lowerValue As String
    value = Trim$(value)
    lowerValue = LCase$(value)

    If Len(value) = 0 Then Exit Function

    If Left$(lowerValue, 8) = "file:///" Then
        value = Mid$(value, 9)
        value = Replace(value, "/", "\")
    ElseIf Left$(lowerValue, 7) = "file://" Then
        value = "\\" & Mid$(value, 8)
        value = Replace(value, "/", "\")
    ElseIf InStr(1, value, "://", vbTextCompare) > 0 Or _
           Left$(lowerValue, 7) = "mailto:" Or _
           Left$(lowerValue, 5) = "ftp:/" Then
        Exit Function
    Else
        value = Replace(value, "/", "\")
    End If

    value = Replace(value, "%20", " ")
    If Not (Mid$(value, 2, 2) = ":\") And Left$(value, 2) <> "\\" Then Exit Function
    NormalizeRegisterPath = value
End Function

Private Function FileExtensionFromPath(ByVal filePath As String) As String
    Dim slashPos As Long, dotPos As Long
    slashPos = InStrRev(filePath, Application.PathSeparator)
    dotPos = InStrRev(filePath, ".")
    If dotPos > slashPos Then FileExtensionFromPath = Mid$(filePath, dotPos)
End Function

Private Function CleanFileName(ByVal value As String) As String
    Dim invalidChars As Variant, i As Long
    invalidChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(invalidChars) To UBound(invalidChars)
        value = Replace(value, CStr(invalidChars(i)), "_")
    Next i
    ' переносы строк (Alt+Enter) и другие управляющие символы недопустимы в имени файла
    For i = 0 To 31
        value = Replace(value, Chr$(i), " ")
    Next i
    Do While InStr(value, "  ") > 0
        value = Replace(value, "  ", " ")
    Loop
    Do While InStr(value, "__") > 0
        value = Replace(value, "__", "_")
    Loop
    value = Trim$(value)
    Do While Len(value) > 0 And (Right$(value, 1) = "." Or Right$(value, 1) = " ")
        value = Left$(value, Len(value) - 1)
    Loop
    CleanFileName = value
End Function

Private Function GetOrCreateRenameLog(ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetOrCreateRenameLog = GetRegisterWorkbook().Worksheets(sheetName)
    On Error GoTo 0
    If GetOrCreateRenameLog Is Nothing Then
        Set GetOrCreateRenameLog = GetRegisterWorkbook().Worksheets.Add(After:=GetRegisterWorkbook().Worksheets(GetRegisterWorkbook().Worksheets.Count))
        GetOrCreateRenameLog.Name = sheetName
    End If
End Function

Private Sub FormatRenameLog(ByVal ws As Worksheet)
    With ws.UsedRange
        .Font.Name = "Times New Roman"
        .Borders.LineStyle = xlContinuous
    End With
    ws.Rows(1).Font.Bold = True
    ws.Rows(1).Interior.Color = RGB(198, 224, 180)
    ws.Columns("A:H").AutoFit
End Sub

' Существует ли файл или папка. Без ошибки на недопустимом или слишком
' длинном пути (Dir$ давал ошибку 52 и обрывал весь запуск).
Private Function PathExists(ByVal filePath As String) As Boolean
    Dim fso As Object
    If Len(filePath) = 0 Then Exit Function
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    PathExists = fso.FileExists(filePath) Or fso.FolderExists(filePath)
    If Err.Number = 18 Then
        On Error GoTo 0
        Err.Raise 18
    End If
    Err.Clear
End Function

' Возвращает ссылку в строке перечня, где она сейчас указывает на currentPath.
' Номер строки из журнала мог устареть (перечень пересобран или отсортирован):
' сначала проверяется строка из журнала, затем ищется весь столбец ссылок.
Private Function RestoreRegisterHyperlinkChecked(ByVal targetWs As Worksheet, ByVal rowNo As Long, _
                                                 ByVal currentPath As String, ByVal filePath As String) As String
    Dim lastRow As Long, r As Long
    Dim foundRow As Long

    ' Ссылка уже указывает на нужный файл (например, перечень пересобран
    ' после отката) - менять нечего, это успех.
    If rowNo >= FIRST_DATA_ROW Then
        If StrComp(RegisterFilePath(targetWs.Cells(rowNo, COL_LINK)), filePath, vbTextCompare) = 0 Then Exit Function
        If StrComp(RegisterFilePath(targetWs.Cells(rowNo, COL_LINK)), currentPath, vbTextCompare) = 0 Then foundRow = rowNo
    End If
    If foundRow = 0 Then
        lastRow = targetWs.Cells(targetWs.Rows.Count, COL_LINK).End(xlUp).Row
        For r = FIRST_DATA_ROW To lastRow
            If StrComp(RegisterFilePath(targetWs.Cells(r, COL_LINK)), filePath, vbTextCompare) = 0 Then Exit Function
            If StrComp(RegisterFilePath(targetWs.Cells(r, COL_LINK)), currentPath, vbTextCompare) = 0 Then
                foundRow = r
                Exit For
            End If
        Next r
    End If
    If foundRow = 0 Then
        RestoreRegisterHyperlinkChecked = "в перечне нет строки со ссылкой на " & currentPath & " - ссылки не менялись"
        Exit Function
    End If
    RestoreRegisterHyperlinkChecked = RestoreRegisterHyperlink(targetWs, foundRow, filePath)
End Function

Private Function CountLines(ByVal text As String) As Long
    Dim parts() As String
    Dim i As Long
    If Len(text) = 0 Then Exit Function
    parts = Split(text, vbCrLf)
    For i = LBound(parts) To UBound(parts)
        If Len(Trim$(parts(i))) > 0 Then CountLines = CountLines + 1
    Next i
End Function

' Лист с полным планом переименования и причинами пропусков (перезаписывается
' при каждом запуске): окно подтверждения показывает только начало списка.
Private Sub WriteRenamePlanSheet(ByVal registerWs As Worksheet, ByVal plan As Collection, ByVal problems As String)
    Dim ws As Worksheet
    Dim item As Variant
    Dim parts() As String
    Dim r As Long, i As Long

    On Error Resume Next
    Set ws = GetRegisterWorkbook().Worksheets(SKIP_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = GetRegisterWorkbook().Worksheets.Add(After:=GetRegisterWorkbook().Worksheets(GetRegisterWorkbook().Worksheets.Count))
        ws.Name = SKIP_SHEET
    End If
    ws.Cells.Clear
    ws.Columns("A:D").NumberFormat = "@"
    ws.Range("A1:D1").Value = Array("Лист перечня: " & registerWs.Name, "Строка", "Старое имя / причина пропуска", "Новое имя")
    ws.Rows(1).Font.Bold = True
    r = 2
    For Each item In plan
        ws.Cells(r, 1).Value = "В плане (до подтверждения)"
        ws.Cells(r, 2).Value = CStr(item("Row"))
        ws.Cells(r, 3).Value = CStr(item("OldName"))
        ws.Cells(r, 4).Value = CStr(item("NewName"))
        r = r + 1
    Next item
    If Len(problems) > 0 Then
        parts = Split(problems, vbCrLf)
        For i = LBound(parts) To UBound(parts)
            If Len(Trim$(parts(i))) > 0 Then
                ws.Cells(r, 1).Value = "Пропуск"
                ws.Cells(r, 3).Value = parts(i)
                r = r + 1
            End If
        Next i
    End If
    ws.Columns("A:B").AutoFit
    ws.Columns("C:D").ColumnWidth = 70
    ' новый лист становится активным - возвращаем пользователя на перечень
    On Error Resume Next
    registerWs.Parent.Activate
    registerWs.Activate
    On Error GoTo 0
End Sub
